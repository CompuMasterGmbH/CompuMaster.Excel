# CompuMaster.Excel.ExcelDataReader

Pass `WorkbookImportLimits` and a cancellation token to `ImportValues` to control the import. [Default limits and precautions for untrusted files](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#import-limits-and-untrusted-input) apply to existing calls too.

Read stored values from XLS, XLSB or XLSX files with [ExcelDataReader](https://github.com/ExcelDataReader/ExcelDataReader) and edit them in an in-memory Open XML workbook on .NET 8 or later.

Use `ExcelDataReaderWorkbookImporter.ImportValuesWithPassword(input, password)` for encrypted XLS, XLSB or XLSX files. The imported workbook starts without encryption. See [opening passwords and exceptions](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#opening-passwords).

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using var result = ExcelDataReaderWorkbookImporter.ImportValues("input.xls");
foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

// Save a separate copy only after reviewing the report.
result.Workbook.SaveAs("converted.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

Every report includes `ValuesOnly`. Formula text does not survive conversion. An absent cached result can appear as an empty cell. The adapter preserves negative time serials in the 1900 system. Calendar dates pass through .NET dates and can lose submillisecond precision. Excel's fictitious 29 February 1900 cannot be represented faithfully. Only selected layout features such as merged ranges and number formats are copied.

Inspect `Report.Issues` before editing or saving. Automatic calculation is disabled during import. Stored results can be stale. With untrusted inputs, isolate the process, limit memory and execution time, and review formulas and links before opening the output in a spreadsheet application. Do not log sensitive formula text.

See the [dated import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) for measurements, limitations, licensing and alternatives.
