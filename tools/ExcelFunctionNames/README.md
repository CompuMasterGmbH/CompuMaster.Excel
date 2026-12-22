# Excel function name verification

This Windows-only developer tool compares Excel's displayed function names with actual BIFF8 add-in references. It reads the repository [catalog](../excel-function-catalog.csv) and [function variants](../excel-function-variants.csv). The import libraries do not depend on Excel.

## Run with desktop Excel

Use a Windows test account with .NET 8 and installed Office display languages. Close Excel before each run. Run only a trusted checkout. The probe creates new workbooks and opens only its own converted workbook with macros and events disabled. Choose a new output directory outside the repository.

```powershell
dotnet run --project tools/ExcelFunctionNames -- de-DE "$env:TEMP/excel-names-de"
dotnet run --project tools/ExcelFunctionNames -- he-IL "$env:TEMP/excel-names-he" --temporary-ui
```

By default the first argument verifies the Office UI LCID. The probe fails on a language mismatch. Changing the thread culture alone does not switch Excel's formula language.

`--temporary-ui` is an optional test aid for Office 16 on Windows. It requires the requested language in the current user's Office display language list. It briefly changes the shared Office preference values `UILanguageTag` and `UIFallbackLanguages` under `HKCU\Software\Microsoft\Office\16.0\Common\LanguageResources`, starts Excel and restores and checks both values immediately. Do not start other Office applications or change language preferences during this interval. If the process is forcibly terminated during startup, check your Office display language before proceeding. This is version-specific. Prefer the [Office language settings](https://support.microsoft.com/en-us/office/languages/language-accessory-pack-for-microsoft-365) when the local configuration differs. The tool does not install language packs.

## Review a run

- `run.txt` records the build, UI and BIFF country pair. `display.tsv` contains invariant and displayed names. `display-changes.tsv` contains only differences. `gaps.tsv` lists omitted or rejected entries. A matching name alone cannot establish function availability.
- `catalog.xlsx` and `catalog.xls` contain inactive formula probes. Service and cube display probes use empty arguments in a separate unsaved workbook with calculation disabled. The tool does not test native calls, add-in registration or the Euro conversion add-in.
- `storage.tsv` lists only BIFF add-in name tokens found through the external sheet and supporting workbook records. `aliases.tsv` contains candidate rows in the format of [BiffAddInNames.tsv](../../ExcelOps-NpoiShared/BiffAddInNames.tsv). A display alias alone never qualifies for import.
- `cases.xlsx` and `cases.xls` evaluate the trusted arguments in [AddInCases.tsv](AddInCases.tsv). Excel recalculates the NPOI import in `converted.xlsx`. `recalculation.tsv` compares the invariant function name and result, including text and Boolean results. The random interval contains a single value. Failure, lost formulas or missing cases in `missing-cases.tsv` cause a nonzero exit.
- To introduce another language, inspect each candidate in a review branch, reject ambiguous names and extend the cases first. Rerun the comparison with the candidate table embedded and require successful recalculation. The [import tests](../../ExcelOpsTest-Import/BiffAliasTests.cs) exercise every promoted row. Treat automatic country selection as a separate decision. Use an explicit `SourceFormulaCulture` when country data is ambiguous.

## Reference runs

Excel 16.0 build 20625 on 22 December 2026 tested 518 of 521 display names per language. The remaining entries were `CALL`, `REGISTER.ID` and `EUROCONVERT`. The two tested languages produced these results.

| Excel UI | BIFF country pair | Changed display names | Localized BIFF names | Recalculated correctly |
| --- | --- | ---: | ---: | ---: |
| German (Germany) | 49 / 49 | 420 | 74 of 93 | 93 of 93 |
| Hebrew (Israel) | 972 / 49 | 0 | 0 of 93 | 93 of 93 |

These runs measure specific expressions and a single Office build. They do not establish parity across historical versions or third-party writers.
