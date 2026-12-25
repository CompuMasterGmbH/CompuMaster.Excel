# Choosing an engine for binary Excel workbooks

**Compared on 21 December 2026.** The [file format table](README.md#file-format-support-by-engine) covers opening files with ExcelOps engines. The following optional packages convert data into an editable in-memory `OpenXmlExcelDataOperations` workbook. Install the reader you need. NuGet brings in the [shared result and report](ExcelOps-OpenXml-Import/README.md) automatically. The Open XML engine itself still expects Open XML input.

| Package | Minimum .NET | Best fit | Main risk |
| --- | --- | --- | --- |
| [CompuMaster.Excel.NpoiApacheEdition](ExcelOps-NpoiApacheEdition/README.md) | 8 | BIFF8 XLS with formulas and stored results. Optional translation of selected add-in names. | Limited styling and objects. Check references, named functions and cached results. |
| [CompuMaster.Excel.ExcelDataReader](ExcelOps-ExcelDataReader/README.md) | 8 | Extract stored values from XLS, XLSB and XLSX. | Expressions are discarded. Text results can be missing. |
| [CompuMaster.Excel.Cellwright](ExcelOps-Cellwright/README.md) | 10 | Use Cellwright's native XLS-to-XLSX conversion, including its style and object mapping. | Localized names can remain. Check converter warnings and schema errors. |

## Import and review

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using var result = NpoiWorkbookImporter.ImportWorkbook("input.xls",
    new NpoiImportOptions { TranslateKnownFunctionNames = true });
// Alternatives with the same result type
// using var result = ExcelDataReaderWorkbookImporter.ImportValues("input.xls");
// using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync("input.xls");

foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

if (result.Report.HasFormulaWarnings)
    throw new InvalidDataException("Review the reported issues before continuing.");

result.Workbook.SaveAs("converted.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

This example requires a conservative formula review. A values-only export deliberately raises a warning, as does a Cellwright conversion containing formulas. For those workflows, decide explicitly which issues to accept. Stop on `InvalidOutput`. Cellwright reports the first SDK schema error found against Office 2019. The other importers do not run a schema check at runtime. A clean schema does not prove that Excel can recalculate the file.

All importers accept a file or a stream, read from the current stream position, leave caller streams open and keep the result in memory. Dispose the result after editing or saving. No recalculation is requested during conversion. Editing cells with calculation disabled can leave stale values. Choose an appropriate recalculation policy for subsequent edits. The Open XML engine's [structural edit rules](ExcelOps-OpenXml/COMPATIBILITY.md) apply after conversion. Size the process for both input and output, isolate untrusted workbooks and restrict execution time and memory. Inspect formulas and links before opening the result in Excel. The report can contain sensitive formula text.

### Opening passwords

Choose one call for the source path or stream. Supply `password` from your application. Callers retain ownership of input streams.

```csharp
using CompuMaster.Excel.ExcelOps;

using var result = NpoiWorkbookImporter.ImportWorkbook(input,
    new NpoiImportOptions { PasswordForOpening = password });
// For stored values from XLS, XLSB or XLSX instead:
// using var result = ExcelDataReaderWorkbookImporter.ImportValuesWithPassword(input, password);
// For Cellwright on .NET 10 or later:
// using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync(input,
//     new CellwrightImportOptions { PasswordForOpening = password });
```

**The new workbook is unencrypted.** Set an output password separately if required. The opening password applies only to file encryption. It does not change worksheet or workbook editing restrictions. Null or empty means no password.

The importers throw `FilePasswordProtectedMismatchException` for recognized missing or incorrect passwords. Check `InnerException` for the original failure. `FilePath` is available for path calls. Earlier versions surfaced reader exceptions directly. A damaged file or an unsupported encryption scheme can still raise a different exception.

NPOI and Cellwright accept encrypted XLS within the limits of their BIFF readers. ExcelDataReader reads XLS directly. For encrypted XLSX and XLSB the adapter first uses the [Open XML package reader](ExcelOps-OpenXml/COMPATIBILITY.md#password-encrypted-workbooks) and applies the configured password-work and ZIP limits before reading stored values. The [format matrix](README.md#open-directly-with-an-editing-engine) describes the tested workbooks.

#### Concurrent NPOI imports

Use separate streams and options for each call. The adapter temporarily sets NPOI 2.7.7's thread-local XLS password only while opening the in-memory snapshot. It clears any inherited value for calls without a password and restores the caller's value even if opening fails.

The importer reads stored BIFF formula tokens. Applications that also use NPOI directly should avoid parsing XLS and XLSX formula text concurrently. The [parser shares the spreadsheet version](https://github.com/nissl-lab/npoi/blob/c2fc4514a3bd3b4e53a74412b04c32c42c40a630/main/SS/Formula/FormulaParser.cs#L90-L113) across instances. In a separate test, `SUM(A:A)` sometimes used the other format's row limit. Treat the [built-in format list](https://github.com/nissl-lab/npoi/blob/c2fc4514a3bd3b4e53a74412b04c32c42c40a630/main/HSSF/UserModel/HSSFDataFormat.cs#L79-L82) as read-only. Changing it can affect subsequent imports in the same process.

### Import limits and untrusted input

All overloads now use `WorkbookImportLimits`. Existing calls can fail on large workbooks that previously imported. The importer takes a snapshot of the settings before reading. Each numeric limit must be positive. Exceeding a limit stops the conversion without returning a partial workbook.

| Setting | Default | Scope per import |
| --- | ---: | --- |
| `MaxInputBytes` | 128 MiB | Source bytes from the current stream position |
| `MaxOutputBytes` | 128 MiB | Generated XLSX package |
| `MaxWorksheets` | 1,000 | Worksheets |
| `MaxCells` | 10,000,000 | Materialized cells |
| `MaxCellVisits` | 50,000,000 | Cell positions scanned by the adapter |
| `MaxTextCharacters` | 134,217,728 | Mapped text, including formulas |
| `MaxMergedRanges` | 100,000 | Merged ranges |
| `MaxStyles` | 64,000 | Cell formats including the default |
| `MaxReportIssues` | 10,000 | All issues including scope notices |
| `MaxReportCharacters` | 4,194,304 | Issue messages, sheet names, addresses and formulas |

For example, restrict an upload to 8 MiB and 100,000 cells. Choose one importer for each stream.

```csharp
using CompuMaster.Excel.ExcelOps;

var limits = new WorkbookImportLimits { MaxInputBytes = 8L * 1024 * 1024, MaxCells = 100_000 };
using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(30));
using var result = NpoiWorkbookImporter.ImportWorkbook(input,
    new NpoiImportOptions { Limits = limits, CancellationToken = stop.Token });
// using var result = ExcelDataReaderWorkbookImporter.ImportValues(input, limits, stop.Token);
// using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync(input,
//     new CellwrightImportOptions { Limits = limits }, stop.Token);
```

A seekable stream with too many bytes remaining fails before the first read. A forward-only stream can consume one extra byte to detect overflow. `WorkbookImportLimitExceededException` exposes `LimitName` and `Maximum`. Invalid packages, ZIP expansion limits and parser errors can raise other exceptions such as `InvalidDataException`. Cancellation is cooperative. A synchronous read, parser call or final workbook open can outlast the requested timeout.

`PackageLimits` uses the [Open XML load limits](ExcelOps-OpenXml/COMPATIBILITY.md#workbook-load-limits) by default. Every generated package must fit both `MaxOutputBytes` and `PackageLimits.MaxInputBytes`. For larger trusted files, review both settings and the expansion limits before raising them.

- NPOI loads the BIFF workbook before mapping limits apply. Visits count physical cells. ExcelDataReader visits every column in each returned row, including empty positions. Both count cell text, formulas and number format strings per mapped cell.
- ExcelDataReader also checks ZIP sizes and expansion before passing XLSB and XLSX packages to the reader. These checks do not control the reader's internal XML processing.
- Cellwright retains its native parser limits and applies stricter input, cell and text limits when requested. Additional checks run on the generated package, including styled empty cells, shared and inline strings, string results, defined names and formulas. Some checks therefore run after the converter has allocated memory.

For untrusted files, run the conversion in an isolated worker with enforced memory and time limits. A small input can require substantial parser memory. These checks do not sanitize links or formulas. Prefer `ImportValues` when expressions are unnecessary and protect reports as workbook data.

### NPOI conversion policy

- By default a formula that cannot be rendered or requires a missing external workbook link stops the import with the address and original exception. Enable `AllowCachedValueFallback` only if a stored result is acceptable. Look for `MissingFormula` in the report. A successfully rendered formula can still contain an unresolved name.
- `TranslateKnownFunctionNames` defaults to false. When enabled, it examines BIFF add-in name tokens. Both country fields must indicate Germany or Austria, or both must indicate Italy. An explicit `SourceFormulaCulture` overrides the fields. Other languages leave the expression untouched. The current allowlist covers 74 German aliases and three [Italian date functions](https://support.microsoft.com/it-it/excel/date-and-time-functions-reference), `DATA.MESE`, `FINE.MESE` and `GIORNI.LAVORATIVI.TOT`. A third-party add-in could reuse a name. Inspect `TranslatedFunction` and `UnresolvedReference` before relying on recalculation.
- NPOI and ExcelDataReader copy selected number formats, merges and visibility. They cannot reproduce full formatting, drawing objects, tables, VBA, protection, defined names or link parts through this mapping. An invalid title such as `Data]1` becomes a unique name such as `Imported1` and produces a warning. Verify references after renaming, especially references constructed from strings.

### Cellwright conversion policy

Cellwright 0.2.0 can emit an empty array literal such as `SUM({})` instead of `SUM({1,2})`. An XML schema check accepts the text. Excel can reject the workbook and discard all formulas on the affected sheet during repair. The adapter checks for these expressions and recognizable external workbook qualifiers before returning a result. It also reports and normalizes zero font sizes and invalid zero underlines.

The default stops on detected unsupported expressions. If preserving stored results is sufficient, pass `new CellwrightImportOptions { AllowCachedValueFallback = true }` as the second argument. This permits dropping affected defined names and replacing unsafe expressions with stored values. Review `OmittedReferences` and `MissingFormula`. An unsupported shared expression or a missing result can still stop the import. The adapter cannot verify every reference or detect all formula losses in the reader.

## Results with the packaged adapters

Windows, Open XML SDK 3.5.1, NPOI 2.7.7 and ExcelDataReader 3.9.0 on .NET 8, Cellwright.Xls 0.2.0 on .NET 10. The NPOI runs enabled name translation. Both formula importers explicitly allowed cached-value fallback. The defaults would stop on unsupported formulas. The numbers below refer to output after saving through the Open XML engine. They measure stored cells and expressions, with no full recalculation. Formula counts describe output formula elements. They cannot establish semantic equivalence or count losses reliably across different array and shared-formula encodings.

| Test | NPOI | ExcelDataReader | Cellwright |
| --- | ---: | ---: | ---: |
| Excel-generated XLS files converted | 137/137 | 136/137 | 137/137 |
| Formula elements in these outputs | 179,500 | 0 | 173,359 |
| Outputs passing schema validation | 137/137 | 136/136 | 137/137 |
| Additional public XLS files converted | 489/489 | 489/489 | 489/489 |
| Formula elements in additional outputs | 279,487 | 0 | 278,944 |
| Additional outputs passing schema validation | 489/489 | 489/489 | 489/489 |

Excel reopened **137/137** output files for both NPOI and Cellwright with link updates disabled. For NPOI, all 297,245 stored values matched the Excel-generated control XLSX. NPOI translated 32,102 expressions, used 14 cached fallbacks in eight workbooks, skipped three chart sheets and differed at 7,689 formula positions, including missing expressions. Cellwright differed at 15 value positions and 42,404 formula positions. It required 6,150 cached fallbacks in 71 workbooks. Array ranges differed in 62 workbooks with Cellwright and none with NPOI. Both retained the tested merge ranges. ExcelDataReader failed on the same BIFF string case as the initial study.

| Excel recalculation sample | NPOI | Cellwright |
| --- | ---: | ---: |
| Retained formula with unchanged result | 74 | 0 |
| Returned `#NAME?` | 0 | 70 |
| Stored value without formula | 0 | 4 |

For this targeted test, Excel recalculated one cell per observed German add-in alias across 25 workbooks. The sample deliberately focuses on localization failures. It does not estimate the success rate of unrelated formulas. All 74 NPOI cells agreed with their stored results. For Cellwright the four constants had already lost their formulas, so only 70 cells could be recalculated. ExcelDataReader intentionally returns values only.

The additional files came from the [FUSE spreadsheet corpus](https://static.barik.net/fuse/index.html). They contained 279,491 formula cells. Selection required BIFF8 formulas and non-English, non-German text with supporting country or domain signals. The 39 estimated content language codes do not indicate 39 formula languages. One Italian workbook accounted for 198 translated calls. NPOI reported 1,146 unresolved name references and four cached fallbacks. These are review counts, not a count of broken formulas. The external files are excluded from this repository and from CI. No automated test covers complete visual fidelity.

A separate .NET 10 run compared 2,040,915 stored values per importer with an independent xlrd 2.0.2 read of these 489 XLS inputs. It matched cells by worksheet order and address, compared text, errors and booleans by type and used absolute and relative tolerances of 10⁻¹² for numbers. The comparison distinguishes empty strings from missing cells. It does not evaluate formulas or compare formatting.

| Additional files compared with xlrd | NPOI | ExcelDataReader | Cellwright |
| --- | ---: | ---: | ---: |
| Workbooks with all stored values matching | 489/489 | 486/489 | 486/489 |
| Text differences | 0 | 2 | 208 |
| Numeric differences | 0 | 5 | 0 |

All five remaining ExcelDataReader numeric differences were date or time fractions below one millisecond. The adapter converts negative OLE time fractions back to signed serials. For example, a value of `-0.125` should remain `-0.125`. Excel serial 60 still shares a .NET date with serial 59. Cellwright differences included line breaks and whitespace.

The following historical comparison describes the initial mappings **before** the packaged adapters added translation, explicit fallback, sheet name repair and chart-sheet handling.

## Choose by what must survive

| Requirement | Where to start | What to verify |
| --- | --- | --- |
| Open a binary `.xls` with an existing ExcelOps adapter | Microsoft Excel on Windows, Spire.XLS or FreeSpire.XLS | Excel installation and automation constraints, or the applicable Spire edition's license and limits. The reader study below did not evaluate Spire. |
| Extract typed values from tabular data | [ExcelDataReader 3.9.0](https://www.nuget.org/packages/ExcelDataReader/3.9.0) | Check missing results, empty strings, error values and dates. The reader exposes stored results. It cannot supply the original formulas for editing or recalculation. |
| Keep editable formulas from Excel 97–2003 files | [NPOI 2.7.7](https://github.com/nissl-lab/npoi/discussions/1985) with an explicit mapping from HSSF to SpreadsheetML | Preserve array ranges, resolve localized add-in names, check external references and recalculate representative cells. |
| Preserve drawings, styles, defined names, tables or PivotTables | Keep the original file and compare the required features after conversion | A successful open or a matching value is insufficient. Neither original prototype mapped all these features. Even the Excel control lost two PivotTable parts. |
| Edit an existing XML workbook | [CompuMaster.Excel.OpenXml](ExcelOps-OpenXml/README.md) or [CompuMaster.Excel.ClosedXml](ExcelOps-ClosedXml/README.md) | Both require conversion before opening binary XLS. [Excel 2002/2003 XML](ExcelOps-OpenXml/COMPATIBILITY.md#earlier-excel-xml-formats) is a different format from binary XLS. |

When the source XLSX is available, use it directly. Converting to XLS and back can turn a structured table reference into a fixed range. For example, Excel changed `SUBTOTAL(105,Table1[Test])` to `SUBTOTAL(105,C2:C29)` in `FormulaTest.xlsx`, sheet `Sheet3`, cell `C30`. Both can agree today and behave differently when a row is added.

## What the round trip preserved

The [repository snapshot](https://github.com/CompuMasterGmbH/CompuMaster.Excel/tree/678fce8a91402bccd0573f6d2823d1d938f9fcd2) contained 402 tracked XLSX files, including synchronized copies. Grouping by SHA-256 yielded 137 distinct workbooks. Excel 16.0 build 20625 on Windows saved each as Excel 97–2003 XLS. Excel then reopened each XLS and saved an XLSX control. Both readers used the same XLS inputs. The prototypes mapped cells to an in-memory package with Open XML SDK 3.5.1 and saved it through `CompuMaster.Excel.OpenXml` on .NET 8.

| Against the original XLSX | Excel control | ExcelDataReader 3.9.0 | NPOI 2.7.7 |
| --- | ---: | ---: | ---: |
| Completed workbooks | 137/137 | 136/137 | 137/137 |
| Workbooks with matching values and types | 136/137 | 112/136 | 134/137 |
| Missing, additional or changed values | 1 | 344 | 10 |
| Missing formula expressions | 0 | 179,188 of 179,188 | 1 of 179,514 |
| Different text in retained formulas | 3,846 | No formulas retained | 41,448 |
| Differences in merged ranges | 0 | 610 | 0 |
| Workbooks with a different sheet list, type or visibility | 0 | 3 | 3 |
| Differences in number format codes | 0 | 948 | 948 |

The failed ExcelDataReader workbook is excluded from all cell counts. These results describe a formula-heavy test collection. They do not predict a success rate for customer files. Different formula text can reflect equivalent syntax. Matching saved results can conceal a formula that fails on recalculation.

### Isolating the reader and mapping steps

Comparing each prototype with the **Excel control** removes differences already present after Excel's own round trip. The one extra value in the control was an empty text result.

- **ExcelDataReader** lost 330 text values out of 296,477 stored values, including 327 nonempty formula results. For example, `GroupBy probes!D1122` in `FormulaReferenceGrouping1900.xlsx` lost the text `Wolf`. Two date serials changed from 60 to 59 during conversion through .NET dates. Eleven Unicode edge cases contained replacement characters. Reading `FormulaReferenceThreshold1900.xls` failed in `XlsBiffFormulaString` with a BIFF record size error. The file contained two 32,766-character results. The exact trigger was not isolated.
- **NPOI** retained all 297,245 stored values. The mapping created nine extra values on chart sheets represented as worksheets. It preserved all 1,391 merged ranges and all 3,358 array ranges after the adapter explicitly mapped each array at its anchor. The expression `ERROR.TYPE(#GETTING_DATA)` was missing at `Information functions!D217` in `FormulaReferenceInformation1900.xlsx`. Its cached value survived.
- **Both mappings** included number formats, sheet visibility and merged ranges where available. Neither implemented full styles, images, charts, defined names, external link parts, tables, PivotTables or conditional formatting. These omissions describe the adapters tested here. They do not establish which features a reader could expose with more work.

### Why an unchanged value can hide a broken formula

In [FormulaReferenceAccrual1900.xlsx](ExcelOpsTest/test_data/FormulaConformance/FormulaReferenceAccrual1900.xlsx), cell `D10` on `Accrued periodic interest` uses [ACCRINT](https://support.microsoft.com/en-us/excel/functions/accrint-function). Excel stored the English name in the original XLSX. In the XLS written by Excel, a [PtgNameX token](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/f9eba5de-1ff6-4d52-9753-f9c1e446c774) referenced the [ExternName record](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/95495582-1465-4bdd-8183-b16f8e8eaf74) for `AUFGELZINS`. NPOI returned that name alongside English `DATE` calls.

| Copy opened in Excel | Saved result | After recalculating D10 |
| --- | ---: | ---: |
| Excel control using `ACCRINT` | 119.658333… | 119.658333… |
| ExcelDataReader output | 119.658333… | Constant, no formula |
| NPOI output using `AUFGELZINS` | 119.658333… | `#NAME?` |
| Same NPOI cell after changing only the name to `ACCRINT` | 119.658333… | 119.658333… |

The scan found 74 distinct German add-in names in 37 Excel-generated XLS files. A scan of the original XLSX worksheet formulas found no German-only function names from the [project dictionary](ExcelOps-OpenXml/GermanFormulaNames.tsv). This finding is specific to the tested files and dictionary.

Of 39,684 formula text differences against the Excel control, 32,102 involved a German name. An experimental comparison restricted replacements to function calls matching both the workbook's add-in name records and the dictionary. It reproduced the control text exactly in 31,989 cases. The other 113 still differed. This was a text comparison. At this prototype stage only the example above underwent a targeted Excel recalculation test.

### Deciding when to translate a function name

The [Excel language probe](tools/ExcelFunctionNames/README.md) compares displayed names, BIFF add-in references and recalculated results. The [import table](ExcelOps-NpoiShared/BiffAddInNames.tsv) is maintained separately from Open XML display names. For example, Hebrew Excel on a German Windows region saved the country pair 972/49 and kept all 93 tested add-in names in English.

All 137 XLS files had the same [BIFF Country record](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/440b4cc6-215f-439a-af5b-f1b666c1af78), with `iCountryDef = 49` and `iCountryWinIni = 49`. These fields describe the locale and system region at save time. Neither identifies the language of a particular function. A workbook saved in Switzerland, for example, could contain names from several languages.

For a converter that supports optional translation, apply these checks per call.

1. Resolve built-in [function IDs](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/87ce512d-273a-4da0-a9f8-26cf1d93508d) directly. Keep invariant names such as `DATE` unchanged, even inside a call to `AUFGELZINS`.
2. For a named call, follow the BIFF reference to its source. An add-in record can refer to a genuine user-defined function. Exclude workbook names, custom functions, quoted text and external workbook references before considering an alias.
3. Use a configured source language or the country codes to prioritize dictionaries. Compare known aliases across languages and check for conflicting English names. For example, the same function appears as `AUFGELZINS` in German, [INTERET.ACC in French](https://support.microsoft.com/fr-fr/excel/functions/accrint-function) and [ACCRINT in Japanese](https://support.microsoft.com/ja-jp/excel/functions/accrint-function). The English spelling alone tells you little about the source language. The original Excel-generated control set exercised German mapping only.
4. Translate only with explicit permission and an unambiguous mapping for the referenced function. Report uncertain cases with the sheet, address and original expression. If the application requires executable formulas, stop on unresolved calls. A values-only export should be a separate explicit choice.

Changing [formula evaluation culture](ExcelOps-OpenXml/COMPATIBILITY.md#choose-a-formula-evaluation-culture-when-opening-workbooks) does not translate stored formulas.

## Package versions and licensing

| Upstream package inspected | Framework assets relevant to ExcelOps | Terms to check |
| --- | --- | --- |
| [Cellwright.Xls 0.2.0](https://www.nuget.org/packages/Cellwright.Xls/0.2.0) | .NET 10 | Apache-2.0. Review its [XLS limitations](https://github.com/WrightDocumentSuite/cellwright/blob/main/docs/xls.md). |
| [ExcelDataReader 3.9.0](https://github.com/ExcelDataReader/ExcelDataReader) | .NET Framework 4.6.2, .NET Standard 2.0 and 2.1, .NET 8 | MIT. Review distribution notices and dependencies. |
| [NPOI 2.7.7](https://www.nuget.org/packages/NPOI/2.7.7) | .NET 8 and 10 | The package declares Apache-2.0. This is the 2.7 version tested. Check [upstream releases](https://github.com/nissl-lab/npoi/releases) for maintenance status and review dependency licenses separately. |
| [NPOI 2.8.2](https://www.nuget.org/packages/NPOI/2.8.2) | .NET Framework 4.7.2, .NET Standard 2.0 and 2.1, .NET 8 and 10 | Official binaries carry an [additional agreement](https://github.com/nissl-lab/npoi/blob/e656cf0cfc91743205728bc07622f37f8c945519/OSMFEULA.txt) with a maintenance fee for covered use and exemptions. Check the agreement shipped with your version. Only package metadata and terms were reviewed for this version. |

The [2.8.0 announcement](https://github.com/nissl-lab/npoi/discussions/1751) explains the change for official binaries. The 2.8.2 package requests license acceptance and its MSBuild target warns unless `AcceptNPOIOSMFLicense` is set. A build setting cannot determine whether a fee applies. A wrapper should leave that decision to its consumer.

The Apache edition pins 2.7.7. Plan for a legacy upstream dependency even when the wrapper receives updates. NPOI brings in [ImageSharp 3.2.1](https://www.nuget.org/packages/SixLabors.ImageSharp/3.2.1) transitively. Review the [Six Labors terms](https://sixlabors.com/pricing/) if you change the dependency graph. A separate edition using official NPOI 2.8+ binaries is [deferred pending licensing clarification](https://github.com/CompuMasterGmbH/CompuMaster.Excel/issues/124). The Apache project links the importer sources from `ExcelOps-NpoiShared` so that a future project can reuse them with its own dependency and licensing metadata.

### Math.NET and the NPOI adapter

Open XML keeps its unsigned [MathNet.Numerics 5.0.0](https://www.nuget.org/packages/MathNet.Numerics/5.0.0) dependency. NPOI 2.7.7 also requests `MathNet.Numerics.Signed`. Both packages contain `MathNet.Numerics.dll` with different assembly identities. Using both files can cause MSB3243 or CS0433.

The NPOI package includes a `buildTransitive` target for SDK-style projects. It selects one assembly for compilation and deployment. A direct Math.NET package reference in the application takes priority. Otherwise the importer checks the restore graph for the current target framework. If other libraries request only the signed variant, it selects that DLL. In all other cases it defaults to unsigned. Both packages remain visible at restore time. Keep the default NuGet build assets enabled.

For example, an existing library returning a signed `Matrix<double>` needs the same identity in the calling application. Selecting the unsigned DLL could cause CS0012. The importer detects the library's package dependency even without a direct reference in the application. If two independent libraries expose incompatible Math.NET identities in their public APIs, a single DLL cannot satisfy both. Use library versions built for the same identity.

The [package consumer test](tools/test-npoi-packages.ps1) runs published applications with direct and indirect references. It exercises Open XML on .NET Framework 4.8 and both Open XML and NPOI on .NET 8 and 10. The .NET 8 test includes a library returning a signed matrix. The .NET 10 test also switches the Math.NET variant in the same publish directory.

## Scope of verification

- The main comparison used stored results with automatic recalculation and external link updates disabled. It matched cells by sheet and address, compared text, errors and booleans by type, and used absolute and relative tolerances of 10⁻¹² for numbers. Recognized calendar dates were adjusted to a common date system. Empty text and an absent value count separately.
- The comparison expanded shared formulas and counted nonempty expressions. It compared array ranges separately. All 273 reader outputs passed Open XML SDK schema validation. Validation cannot establish calculation or visual equivalence.
- Four encrypted fixtures used unencrypted comparison copies created by Excel. This study did not test password preservation, XLSB conversion, rendering, full recalculation, Linux or macOS. The original source files were unchanged.
