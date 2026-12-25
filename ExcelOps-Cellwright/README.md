# CompuMaster.Excel.Cellwright

Set `CellwrightImportOptions.Limits` and pass a cancellation token to `ImportWorkbookAsync` to control the import. [Default limits and precautions for untrusted files](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#import-limits-and-untrusted-input) apply to existing calls too.

Convert legacy XLS files to editable Open XML workbooks in memory on .NET 10 or later using [Cellwright.Xls](https://www.nuget.org/packages/Cellwright.Xls/0.2.0) (Apache-2.0).

Set `CellwrightImportOptions.PasswordForOpening` for encrypted XLS files. The imported workbook starts without encryption. See [opening passwords and exceptions](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#opening-passwords).

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync("input.xls");
foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

// Save a separate copy only after reviewing the report.
result.Workbook.SaveAs("converted.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

Cellwright maps the XLS workbook to XLSX. The adapter reports and repairs zero font sizes and invalid zero underlines. By default, the import stops when it detects an empty array literal such as `SUM({})` or a reference to an external workbook without the required link information. Excel can otherwise reject the whole workbook. If losing these expressions is acceptable, pass `new CellwrightImportOptions { AllowCachedValueFallback = true }` as the second argument. Inspect `MissingFormula` for cached cells and `OmittedReferences` for dropped defined names. Shared expressions and cells without a stored value can still cause an exception.

Cellwright 0.2.0 cannot safely transfer array constants in many of the tested files. Prefer the NPOI importer if you need to recalculate these formulas or translate supported German and Italian function names. The report includes reader and writer warnings, a reminder to check formulas and the first Open XML schema error, if found. Treat `InvalidOutput` as a reason to stop before using the workbook. The importer does not translate localized names or guarantee full fidelity. In particular, VBA cannot be retained in XLSX.

Inspect `Report.Issues` before editing or saving. Automatic calculation is disabled during import. Stored results can be stale. With untrusted inputs, isolate the process, limit memory and execution time, and review formulas and links before opening the output in a spreadsheet application. Do not log sensitive formula text.

See the [dated import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) for measurements, limitations, licensing and alternatives.
