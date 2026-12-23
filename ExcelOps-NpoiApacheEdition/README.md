# CompuMaster.Excel.NpoiApacheEdition

Set `NpoiImportOptions.Limits` and `CancellationToken` to control the import. [Default limits and precautions for untrusted files](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#import-limits-and-untrusted-input) apply to existing calls too.

Import an Excel 97–2003 XLS file into an editable in-memory Open XML workbook on .NET 8 or later. No desktop Excel installation is required.

Set `NpoiImportOptions.PasswordForOpening` for encrypted XLS files. The importer restores NPOI's previous thread-local password after opening. The imported workbook starts without encryption. See [opening passwords and exceptions](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#opening-passwords).

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using var result = NpoiWorkbookImporter.ImportWorkbook("input.xls");
foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

// Save a separate copy only after reviewing the report.
result.Workbook.SaveAs("converted.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

The importer copies typed cells, cached results, formula expressions, array ranges, worksheet visibility, number formats and merged ranges. It skips chart sheets. Full styling, names, link parts, images, tables, pivots, protection and VBA are outside the mapping.

Both translation and fallback are off by default. Pass `NpoiImportOptions` to enable `TranslateKnownFunctionNames` for selected German or Italian add-in names, or `AllowCachedValueFallback` to keep a stored result when an expression cannot be rendered or depends on an external workbook link that cannot be transferred. The report identifies affected cells. Supply `SourceFormulaCulture` when you know the original language.

This MIT wrapper pins [NPOI 2.7.7](https://www.nuget.org/packages/NPOI/2.7.7) (Apache-2.0). Treat this as a legacy dependency. Wrapper updates do not imply upstream maintenance. Review transitive dependencies separately. The official 2.8 binaries have additional terms and are excluded.

Open XML uses unsigned `MathNet.Numerics`. NPOI brings in `MathNet.Numerics.Signed` as well. The importer selects the unsigned DLL by default. It honors a direct Math.NET reference in your application and also selects the signed DLL when other libraries require only that variant. Both packages may appear in the restore graph. Leave the default `buildTransitive` assets enabled so SDK-style projects compile and publish with one DLL. See [Math.NET compatibility](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#mathnet-and-the-npoi-adapter) for details.

Inspect `Report.Issues` before editing or saving. Automatic calculation is disabled during import. Stored results can be stale. With untrusted inputs, isolate the process, limit memory and execution time, and review formulas and links before opening the output in a spreadsheet application. Do not log sensitive formula text.

See the [dated import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) for measurements, limitations, licensing and alternatives.
