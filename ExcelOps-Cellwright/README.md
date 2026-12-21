# CompuMaster.Excel.Cellwright

Convert legacy XLS files to editable Open XML workbooks in memory on .NET 10 or later using [Cellwright.Xls](https://www.nuget.org/packages/Cellwright.Xls/0.2.0) (Apache-2.0).

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync("input.xls");
foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

// Save a separate copy only after reviewing the report.
result.Workbook.SaveAs("converted.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

Cellwright performs the entire conversion. The report includes reader and writer warnings, a reminder to check formulas and the first Open XML schema error, if found. Treat `InvalidOutput` as a reason to stop before using the workbook. The importer does not translate localized names or guarantee full fidelity. In particular, VBA cannot be retained in XLSX.

Inspect `Report.Issues` before editing or saving. Automatic calculation is disabled during import. Stored results can be stale. With untrusted inputs, isolate the process, limit memory and execution time, and review formulas and links before opening the output in a spreadsheet application. Do not log sensitive formula text.

See the [dated import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) for measurements, limitations, licensing and alternatives.
