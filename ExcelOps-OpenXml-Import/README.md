# CompuMaster.Excel.OpenXml.Import

`WorkbookImportLimits` controls input, output, cell mapping and report sizes across the three importers. [Default limits and precautions for untrusted files](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#import-limits-and-untrusted-input) apply to existing calls too.

Shared types for in-memory workbook imports on .NET 8 or later. Install a reader to create a `WorkbookImportResult`.

Readers accept opening passwords for supported input formats. The imported workbook starts without encryption. See [opening passwords and exceptions](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#opening-passwords).

- `CompuMaster.Excel.NpoiApacheEdition` imports XLS cells and formulas with optional named-function translation.
- `CompuMaster.Excel.ExcelDataReader` imports stored values from XLS, XLSB and XLSX.
- `CompuMaster.Excel.Cellwright` converts XLS through Cellwright on .NET 10.

The disposable result owns an editable `OpenXmlExcelDataOperations` instance. Its `Report` records output counts and conversion issues. `HasFormulaWarnings` is conservative. A false value cannot guarantee correct recalculation. Reader overloads accepting a stream start at its current position and leave it open.

Inspect `Report.Issues` before editing or saving. Automatic calculation is disabled during import. Stored results can be stale. With untrusted inputs, isolate the process, limit memory and execution time, and review formulas and links before opening the output in a spreadsheet application. Do not log sensitive formula text.

See the [dated import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) for measurements, limitations, licensing and alternatives.
