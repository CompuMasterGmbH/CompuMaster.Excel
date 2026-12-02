# Release notes

## Unreleased

### Breaking Changes

- BREAKING CHANGE: `CompuMaster.Excel.OpenXml` applies default workbook load limits to compressed input, ZIP entry count, ZIP expansion, compression ratio and XML parts. Set `ExcelDataOperationsOptions.OpenXmlPackageLoadLimits` to raise a limit for trusted input.

- BREAKING CHANGE: `CompuMaster.Excel.ExcelOps` adds a strict default for known structural formula and reference update differences in `CompuMaster.Excel.EpplusFreeFixCalcsEdition`, `CompuMaster.Excel.EpplusPolyformEdition`, `CompuMaster.Excel.FreeSpireXls`, and `CompuMaster.Excel.SpireXls`, including whole-row and whole-column edits on worksheets with embedded charts. Affected edits now throw `StructuralReferenceCompatibilityException` before changing the workbook. To retain the previous behavior, set `ExcelDataOperationsOptions.AllowKnownStructuralReferenceDifferences = True` before constructing the engine.
- BREAKING CHANGE: `CompuMaster.Excel.OpenXml` rejects column edits when retaining a chart's physical dimensions requires width metrics for an unverified Normal font. Set `AllowKnownStructuralReferenceDifferences = True` to permit the width estimate, or use a supported font.
- BREAKING CHANGE: `CompuMaster.Excel.OpenXml` captures the opening thread's culture for formula evaluation when no workbook or formula session culture is supplied. Locale-sensitive formulas may return different results. Set `FormulaEvaluationCulture = CultureInfo.InvariantCulture` in the workbook options to retain the previous default.

### Changes

- `CompuMaster.Excel.OpenXml` adds creation, inspection, refresh, layout editing and removal for classic worksheet PivotTables. `CompuMaster.Excel.ExcelOps` supplies the layout, aggregation and report metadata types.

- `CompuMaster.Excel.OpenXml` adds workbook editing APIs for stored cell styles, named styles, workbook design colors, sheet views and print settings, worksheet rules, tables, filtering, sorting, drawings, hyperlinks and notes. It also adds rectangular value reads and writes and workbook output to caller-provided streams. `CompuMaster.Excel.ExcelOps` supplies the shared editing data types and the conditional HTML option.

- `CompuMaster.Excel.OpenXml` preserves supported cell styles, sheet geometry, print settings, conditional formatting, data validation, notes and hyperlinks when importing Excel 2002/2003 XML Spreadsheet. `CompuMaster.Excel.ExcelOps` exposes the legacy header/footer culture option.
- `CompuMaster.Excel.OpenXml` opens historical Agile cipher variants and adds RSA certificate encryption. `CompuMaster.Excel.ExcelOps` exposes the opening certificate option and the Office extensible provider contract used by `CompuMaster.Excel.OpenXml`.
- `CompuMaster.Excel.OpenXml` adds XLAM package support and imports Excel 2002/2003 XML Spreadsheet and Flat OPC into editable workbooks for saving as Open XML packages.
- `CompuMaster.Excel.OpenXml` opens password-protected Office Agile and Standard workbooks, preserves encryption on save, and supports setting a password, changing it, and making explicit plaintext copies. `CompuMaster.Excel.ExcelOps` adds encryption metadata and password hashing limits to `OpenXmlPackageLoadLimits`.
- `CompuMaster.Excel.OpenXml` reduces repeated worksheet range work during recalculation and matches the reference Excel build for near-zero cancellation and intermediate division rounding.
- `CompuMaster.Excel.ExcelOps` adds `ExcelDataOperationsOptions.FormulaEvaluationCulture` for locale-sensitive formula evaluation in `CompuMaster.Excel.OpenXml`. The former `FormulaCulture` property remains available as an obsolete alias.
- `CompuMaster.Excel.OpenXml` updates last-used-cell lookups immediately after editing sheet contents or structure and reuses the bounds per worksheet during a recalculation run.
- `CompuMaster.Excel.OpenXml` preserves registered external workbook references when rewriting local references during structural edits.
- `CompuMaster.Excel.ExcelOps` adds single-sheet and group sheet transfer methods with positional overloads, destination names and indexes in the results, and a per-call copy formula mode. `CompuMaster.Excel.MicrosoftExcel` supports native copy and move, including chart sheets. `CompuMaster.Excel.OpenXml` supports both copy modes and moves for compatible groups of worksheets and classic chart sheets. A move updates supported direct references in the source and destination workbooks.
- `CompuMaster.Excel.OpenXml` updates supported classic chart references, cached points, and drawing anchors during structural edits, including complete source deletions in supported multiple-series column, line and scatter charts. Transfers can include embedded classic charts. Worksheet renames also update supported ChartEx source names. `CompuMaster.Excel.MicrosoftExcel` implements the common worksheet rename method using Excel's native reference updates.
- `CompuMaster.Excel.OpenXml` adds workbook sessions for incoming reference rewrites, move updates in additional open workbooks, and links between workbooks saved after the transfer.
- `CompuMaster.Excel.OpenXml` supports deleting selected rows in an Excel table's data body, including the first data row, deleting the totals row, and moving a table through whole-column edits before it.
- `CompuMaster.Excel.OpenXml` supports clearing an entire supported table data body with Excel's retained insertion row. Whole-column edits update table columns, structured references and supported table filters, including tables with hidden headers. After deleting a filtered column, the engine reapplies supported numeric filters to the remaining cells.
- `CompuMaster.Excel.OpenXml` updates supported classic charts and uncached ChartEx sources when an entire table data body is cleared. Classic chart caches discard the values of cleared cells and retain the reference to the blank insertion row.
- `CompuMaster.Excel.OpenXml` follows Excel's three embedded chart placement modes during supported whole-row and whole-column edits. A fully covered resizable chart is removed or reduced to zero size on the edited axis according to the worksheet's original used range.
- `CompuMaster.Excel.OpenXml` preserves widths and visibility during whole-column edits. It rejects deleting only hidden columns while a table filter is active, as Excel does. Set `AllowKnownStructuralReferenceDifferences` to allow supported deletions in this case.
- `CompuMaster.Excel.OpenXml` transfers supported workbook and worksheet-local defined names, including constants, absolute ranges and calculated names. It preserves their bindings during name collisions and retains relative and mixed references to the transferred worksheet using the name, including explicitly qualified references in workbook names.
- `CompuMaster.Excel.OpenXml` updates absolute coordinates in relative and mixed defined names during supported structural edits and preserves the offsets used by formulas that refer to those names.
- `CompuMaster.Excel.OpenXml` rewrites supported dynamic spill references and uncached ChartEx source ranges and drawing anchors during structural edits. Deleting an entire supported ChartEx value source removes the affected series and retains the chart.
- `CompuMaster.Excel.OpenXml` copies and moves supported ChartEx charts, including chart sheets, and updates their direct external sources in attached workbooks. The `CompuMaster.Excel.ExcelOps` option `AllowKnownStructuralReferenceDifferences` lets callers keep chart series in documented group moves where Microsoft Excel clears them.
- `CompuMaster.Excel.OpenXml` preserves direct 3-D coordinates during single-sheet shifts and updates the endpoint names when a worksheet is renamed.
