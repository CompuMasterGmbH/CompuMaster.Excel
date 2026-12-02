# CompuMaster.Excel.ClosedXml

An MIT-licensed ClosedXML engine for the ExcelOps API on .NET Framework 4.8 and .NET 6 or later. It runs independently of Microsoft Excel.

```vb
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions

Using workbook As New ClosedXmlExcelDataOperations(
    "input.xlsx", OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
    Dim sheetName = workbook.WorkSheetNames()(0)
    workbook.WriteCellValue(sheetName, 0, 0, "Updated title")
    workbook.SaveCopyAs("output.xlsx", SaveOptionsForDisabledCalculationEngines.NoReset)
    Dim html = workbook.ExportSheetToHtml(sheetName, New HtmlSheetExportOptions()).ToString()
End Using
```

The adapter opens workbooks and templates from a path, byte array, or stream and saves them to `.xlsx`, `.xlsm`, `.xltx`, or `.xltm`. ExcelOps addresses are zero-based. The adapter exposes cell values, formulas, number formats, protection, merged ranges, column auto-fit, sheet visibility, sheet and cell selection, and worksheet copies between ClosedXML workbooks. Use `CopyWorksheetFormulaMode.PreserveFormulas` to copy formulas verbatim. Whole-sheet moves and Excel-compatible reference rewriting during copies require a different engine.

Structural row, column, and cell changes use ClosedXML's native reference updates. A request to disable these updates throws `NotSupportedException`. Reference updates follow ClosedXML's coverage. The adapter rejects structural changes in workbooks with charts by default because it cannot update chart references. Set `AllowKnownStructuralReferenceDifferences` to opt in to native changes in these workbooks. Recalculation uses ClosedXML's formula engine. Loading leaves stored formula results in place by default. Use `FormulaCalculationMode.CalculateIfMissing` to calculate a missing result explicitly. A request to recalculate a cell can also evaluate dirty formulas elsewhere in the workbook. Saving can persist cached results without calculation. Cached formula text containing characters invalid in XML raises `NotSupportedException` on save. A cache reset omits those results from the saved copy. Set `AutoCalculationResetToEnabledForAllSavedWorkbooks = False` to keep manual calculation mode in saved files. Use each workbook instance from one thread at a time.

HTML export uses the shared ExcelOps worksheet and workbook API. It supports worksheet ranges, configurable header rows, merged cells, formatted values, common font and alignment styles, direct RGB colors, and the shared export resource limits. HTML export cannot render pictures, charts, or conditional formatting. A request to include pictures or charts on a worksheet that contains them throws `NotSupportedException`.

Chart rendering, PDF export, printing, encrypted files, and the legacy binary workbook formats are outside the adapter's supported operations. Chart-sheet names can be listed. VBA support covers detecting, preserving, and removing existing projects. Call `RemoveVbaProject()` before converting a workbook to a macro-free file.

See the [ClosedXML project](https://github.com/ClosedXML/ClosedXML) for its Excel file and formula coverage.
