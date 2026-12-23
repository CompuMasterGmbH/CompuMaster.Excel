# Open XML Excel compatibility

Use the [worksheet function catalog](../tools/excel-function-catalog.csv) to find the official Microsoft documentation, evaluator coverage, and Excel reference cases for each function. The [engine guide](README.md) describes supported workbook operations. This page gives examples for behavior that differs from Excel and for extensions supplied by the Open XML engine.

## Asynchronous operations

| Operation | What the caller can await | Limits |
| --- | --- | --- |
| Open, reload, save, save a copy, recalculate or export PDF | These Open XML operations are synchronous. | Calling them inside an `async` method still occupies the calling thread. |
| [HTML file export](../ExcelOps/README.md#html-ranges-and-asynchronous-exports) | `ExportSheetToHtmlFileAsync` and `ExportWorkbookToHtmlFileAsync` return a task that completes after writing and closing the file. | Rendering runs synchronously before the file write. Set `CancellationToken` on the export options for cooperative cancellation. Avoid the obsolete `Async Sub` wrappers. |
| [Reverse formula dependency index](#prepare-automatic-calculation-for-interactive-editing) | `PrepareReverseDependencyIndexAsync(token)` builds the index on a background task. | Requires recorded dependencies. It can return `false` if the graph is incomplete or changes. It does not recalculate formulas. |

### Keeping a desktop UI responsive

For a standalone export, run the synchronous work on a worker thread. This example opens a private workbook from disk, so it excludes unsaved edits in another instance. Let the worker own the workbook through disposal and await the task to observe failures.

```csharp
using System.Threading;
using System.Threading.Tasks;
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

static Task ExportReportAsync(string input, string output, CancellationToken token)
{
    return Task.Run(() =>
    {
        using var workbook = new OpenXmlExcelDataOperations(
            input, OpenMode.OpenExistingFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
        token.ThrowIfCancellationRequested();
        workbook.ExportWorkbookToPdf(output);
    }, token);
}

await ExportReportAsync("report.xlsx", "report.pdf", CancellationToken.None);
```

The token can cancel the task before it starts or stop the example between opening and exporting. It cannot interrupt an open or PDF export already in progress. `Task.Run` occupies a worker thread during the operation. Limit concurrent jobs on a server to bound CPU and memory use.

[Concurrent workbook access](#concurrent-workbook-access) is a separate concern. In particular, `Task.WhenAll` does not make multiple calls on the same workbook atomic. Independent workbooks in different formula sessions can perform ordinary operations concurrently.

## Concurrent workbook access

A single Open XML workbook instance supports concurrent calls to its public operations.
Each operation uses one coherent workbook state, including range reads, sheet transfers,
calculation, save, clone, and export. Use application-side coordination when a sequence
of separate calls must run as a unit. For example, selecting a sheet and then exporting
the selection are two operations.

Workbooks in the same `ExcelFormulaSession` share a monitor so a calculation can resolve
references and publish dependent values consistently across those workbooks. Unrelated
workbooks can proceed independently during ordinary operations. Structural operations
that coordinate multiple workbooks acquire the structural session monitor first and then
the workbook monitors in a stable order.

If `Close` or `Dispose` wins the race with a workbook operation, operations that require
an open workbook throw `InvalidOperationException`. If loading the backing file fails
while reloading, the workbook is closed. Coordinate its lifetime at the application level
if it must stay open across several calls. Coordinate access to the same output file or caller-owned
streams, builders, options, and address objects when sharing them across operations.

Custom formula functions and managed RTD providers can read through their
`ExcelFormulaContext` synchronously on the callback thread. The context expires when the
callback returns. A callback or a custom formula clock must avoid direct workbook and
session calls and must not wait for other work that needs the workbook monitor. An attempt
to call a synchronized workbook or session API from the callback is rejected before it
acquires the monitor. Keep callbacks short because they execute during calculation.

HTML output uses one captured workbook state. Overridable HTML markup hooks run after
that state has been captured. Use these hooks to customize markup. Supply sheet
selection, bounds, formula behavior, and chart options before calling the export.

Treat all EPPlus 4 variants as non-thread-safe. Applications using those engines must
synchronize access to the underlying workbook, including when calling shared methods
on `ExcelDataOperationsBase`.

## Workbook load limits

For conversion from XLS, XLSB or XLSX, also review the [import limits and parser-specific restrictions](../XLS-IMPORT.md#import-limits-and-untrusted-input).

The Open XML engine checks the compressed input and ZIP expansion before opening a workbook. It reads each entry through a fixed-size buffer to confirm its uncompressed size, and applies character limits to the SDK and the engine's package XML readers. File paths, byte arrays and streams use the same limits. [Open XML SDK OpenSettings](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.opensettings) / [EPPlus4 load-limit design](https://github.com/CompuMasterGmbH/CompuMaster.Excel/pull/22)

| Limit | Default |
| --- | ---: |
| Compressed or encrypted input | 128 MiB |
| ZIP entries | 20,000 |
| Uncompressed size per entry | 512 MiB |
| Total uncompressed size | 1 GiB |
| Uncompressed size per `.xml`, `.rels` or `.vml` entry | 128 MiB |
| Decoded characters per XML part in the SDK and engine XML readers | 134,217,728 |
| Uncompressed to compressed size ratio per entry | 200:1 |
| Office encryption metadata | 1 MiB |
| Office password hash iterations during opening | 1,000,000 |

When a package exceeds a limit during opening, the engine raises `FileCorruptedOrInvalidFileFormatException`. For a limit enforced before parsing, the inner `InvalidDataException` identifies the limit that was exceeded. An XML reader can raise an `XmlException` when reading a part on demand. Set a limit explicitly for a trusted workbook that needs it.

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    OpenXmlPackageLoadLimits = new OpenXmlPackageLoadLimits(maxInputBytes: 192L * 1024 * 1024)
};
using var workbook = new OpenXmlExcelDataOperations("trusted-report.xlsx", OpenMode.OpenExistingFile, options);
```

The limits bound package reading. For processing files supplied by unknown parties, also set application-level time and memory limits, and keep formula recalculation disabled unless the workflow requires it.

## Earlier Excel XML formats

Binary Excel 97–2003 files and Excel 2002/2003 XML spreadsheets require different readers. The [XLS import comparison](../XLS-IMPORT.md) covers the three optional import packages, 137 Excel control files and 489 additional workbooks. Open XML continues to use the unsigned `MathNet.Numerics` 5.0.0 package. The optional [NPOI importer](../ExcelOps-NpoiApacheEdition/README.md) handles the additional signed dependency during the build. A formula can retain its saved result but return `#NAME?` when recalculated if a converter writes a localized add-in name such as `AUFGELZINS` instead of [ACCRINT](https://support.microsoft.com/en-us/excel/functions/accrint-function). Verify the stored formula and recalculate representative cells after converting.

| Input | Open XML engine behavior |
| --- | --- |
| Transitional XLSX, XLSM, XLTX, XLTM and XLAM | Opens and saves the corresponding package type. Add-in packages retain supported parts. |
| Strict XLSX | Opens and reads the Strict workbook through the SDK. Saving an edited workbook can convert parts to Transitional. The engine does not offer a Strict output mode. |
| Flat OPC XML (Excel workbook package) | Imports the serialized package for editing. Use the proper package extension such as `.xlsx` or `.xlsm` when saving a copy. |
| Excel XML Spreadsheet (Excel 2002/2003) | Imports editable cells, cached formula results, standard R1C1 references, sheet and print layout, and supported styles and cell rules. Save the converted workbook as `.xlsx`. |
| Binary BIFF `.xls`, `.xla`, and binary `.xlsb` | Use Excel or a compatible binary-format converter to save an XML workbook. Choose `.xlsm` when the conversion must retain VBA. |
| Excel OpenDocument `.ods` and text interchange formats | Import or convert in Excel, or use a format-specific reader. The Open XML editor operates on SpreadsheetML workbooks. |

The Excel 2002/2003 importer carries over cell, row and column styles, named styles and their inheritance, fonts, fills, borders, alignments, and supported number formats. It imports rich text, note text and authors, hyperlinks and tips, cell validation, and common conditional styles. It also preserves row heights, column widths, hidden rows and columns, selected and hidden sheets, zoom, gridlines, frozen panes, defined names, margins, page orientation, manual page breaks, print ranges, repeating titles and header/footer text.

Paragraph and shape layout outside that mapping can differ. Column widths use a seven-pixel digit width for the Normal font. The original stored RGB colors are retained even where Excel applies its legacy palette when reading XML. Legacy notes are recreated as Excel notes using default dimensions and a position derived from the cell. If the XML has localized German header/footer codes, set `OpenXmlLegacyHeaderFooterCulture` to a German culture. Invariant/English codes are the default, and other localized token sets require prior conversion. Array formulas, pivot tables, XML mappings, multiple or offset tables, and legacy rule formats outside the documented mapping remain conversion cases for Excel. Content the XML format itself dropped, such as embedded charts and pictures, requires the source workbook. [Features Excel retains in XML Spreadsheet 2003](https://support.microsoft.com/en-gb/excel/what-s-lost-when-i-save-my-workbook-as-an-xml-spreadsheet-2003-file)

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    OpenXmlLegacyHeaderFooterCulture = System.Globalization.CultureInfo.GetCultureInfo("de-DE")
};
using var workbook = new OpenXmlExcelDataOperations("excel-2003.xml", OpenMode.OpenExistingFile, options);
workbook.SaveCopyAs("migrated.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

## Workbook filename extensions

Open XML uses the standard Office filename extensions by default. Set `ExcelDataOperationsOptions.OpenXmlWorkbookFileFormats` to `OpenXmlWorkbookFileFormats.CompuMaster` to enable `.cmxlsx`, `.cmxlsm`, `.cmxltx`, `.cmxltm` and `.cmxlam` for output. Use `OfficeAndCompuMaster` to enable both sets. Both CompuMaster profiles prefer `.cmxlsx` as the default. Each alias maps to the same Open XML package type and macro handling as its Office counterpart.

The output filename must have an extension included in the selected policy. The engine still detects the package type from the file contents when opening an existing workbook. An application can define its own extension mapping with the `OpenXmlWorkbookFileFormats` constructor.

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    OpenXmlWorkbookFileFormats = OpenXmlWorkbookFileFormats.OfficeAndCompuMaster
};
using var workbook = new OpenXmlExcelDataOperations("report.xlsx", OpenMode.OpenExistingFile, options);
workbook.SaveCopyAs("report.cmxlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

## Password-encrypted workbooks

Open an Office Agile or Standard AES workbook by setting `ExcelDataOperationsOptions.PasswordForOpening` before opening it from a path, byte array or stream. A missing or incorrect password raises `FilePasswordProtectedMismatchException`. The opening password applies only to encrypted input. The engine verifies Agile integrity before opening the decrypted ZIP package. Standard verifies the password and the package structure and has no equivalent authenticated integrity tag. The load limits cover the encrypted input, password work and the decrypted package. [Microsoft Office encryption specification](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2995dc93-0564-468c-891a-d950464479fb)

`Save`, `SaveAs` and `SaveCopyAs` preserve encryption and the opening password by default. An existing Standard-encrypted workbook retains its Standard AES key size. New encrypted output defaults to Agile with AES-256, SHA-512 and 100,000 password hash iterations. The engine constructs the plaintext package in memory and writes only encrypted data to the temporary output file.

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
{
    PasswordForOpening = existingPassword
};
using var workbook = new OpenXmlExcelDataOperations("protected.xlsx", OpenMode.OpenExistingFile, options);
workbook.WriteCellValue("Inputs", 0, 0, "Updated");
workbook.Save(false, SaveOptionsForDisabledCalculationEngines.NoReset);
workbook.SaveCopyAs("protected-copy.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset,
    fileEncryptionPassword: copyPassword);
workbook.SaveCopyAs("plain-copy.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset,
    fileEncryptionPassword: null);
```

Use `SetFileEncryptionPassword` on a new or open workbook to set the password for subsequent saves. Call `RemoveFileEncryption` before saving to persist a plaintext version. The password argument on `SaveCopyAs` controls only the separate copy. Excel's **Encrypt with Password** command produces an opening password. Worksheet and workbook structure protection use separate APIs. [Excel file protection](https://support.microsoft.com/en-us/excel/protection-and-security-in-excel)

Use the encryption method overload only when an older reader requires Standard Encryption. Standard uses AES in ECB mode with SHA-1 and 50,000 password hash iterations. The encryption method can be selected for the current workbook or for a single copy.

```csharp
workbook.SetFileEncryptionPassword(existingPassword, OpenXmlFileEncryptionMethod.StandardAes128);
workbook.SaveCopyAs("office-2007-copy.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset,
    copyPassword, OpenXmlFileEncryptionMethod.StandardAes128);
```

### Historical Agile algorithms

Existing Agile packages can use AES, RC2, DES, DESX, 3DES or 3DES_112 with CBC or 8-bit CFB, within the supported key sizes. The reader supports SHA-1, SHA-2, MD2, MD4, MD5, RIPEMD-128, RIPEMD-160 and Whirlpool as applicable. Newly saved Agile workbooks use AES-256-CBC and SHA-512. Use this reader to migrate files that rely on older algorithms. Vendor-defined Agile algorithms require their original implementation. [MS-OFFCRYPTO specification](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2995dc93-0564-468c-891a-d950464479fb)

### RSA certificate encryption

Supply a matching X.509 certificate with an RSA private key to open a protected workbook. Set a public recipient certificate to encrypt subsequent saves. The engine stores only the public portion for writing and uses RSA PKCS#1 key wrapping for the Agile package key. Ordinary saves retain the recipient for a single-recipient input. For a file with multiple recipients, explicitly choose new output protection before saving so the recipient set cannot change silently.

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    OpenXmlCertificateForOpening = certificateWithPrivateKey
};
using var workbook = new OpenXmlExcelDataOperations("certificate.xlsx", OpenMode.OpenExistingFile, options);
workbook.SetFileEncryptionCertificate(recipientPublicCertificate);
workbook.SaveCopyAs("new-recipient.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
```

### Office extensible encryption providers

Implement `IOpenXmlExtensibleEncryptionProvider` around a trusted vendor implementation. The engine matches its configured GUID to the Office compound container and verifies the declared provider identifier. The adapter authenticates and decrypts the container, or encrypts a package and writes a complete Office extensible encryption container. The engine applies its package limits to the decrypted ZIP and checks the provider's output before replacing a destination file. Provider URLs in input serve as metadata. [Microsoft extensible encryption header](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/a922e41e-63f2-4701-8521-7f5d221a7ce0)

```csharp
var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    OpenXmlExtensibleEncryptionProvider = trustedProvider
};
using var workbook = new OpenXmlExcelDataOperations("provider.xlsx", OpenMode.OpenExistingFile, options);
workbook.SaveCopyAs("provider-copy.xlsx", false, SaveOptionsForDisabledCalculationEngines.NoReset);
// To migrate to a different provider, call workbook.SetFileEncryptionProvider(otherTrustedProvider).
```

Information Rights Management and sensitivity-label encryption require the corresponding Microsoft service and credentials. Binary `.xls` password protection uses separate XOR and RC4 procedures. [Microsoft file encryption overview](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/806f2b53-1915-4fd5-9e28-385ad2ab5513)

## Formula syntax and calculation

- **Missing and existing results.** Suppose `A1` contains `B1+1`, its saved result is 11, and the application writes 20 to `B1`. In manual mode, `CalculateIfMissing` still reads 11. Use `RecalculateCell("Sheet1", 0, 0)` before reading `A1` to get 21. To calculate after value edits, enable the evaluator and set `CalculateOnCellEdit = True` when opening the workbook in automatic mode.
- **Floating-point results.** At the outermost addition or subtraction, Open XML follows the reference Excel behavior of returning zero when opposite-signed operands nearly cancel. For example, `=(1+7*2^-52)-1` returns zero, while `=((1+7*2^-52)-1)*1` retains a nonzero residual. The `SUM` function applies the adjustment to its final addition. Division reproduces the intermediate binary rounding measured in the reference Excel build. These rules affect fresh calculation and leave existing cached results intact until recalculation. [Excel floating-point arithmetic](https://learn.microsoft.com/en-us/office/troubleshoot/excel/floating-point-arithmetic-inaccurate-result)
- **Known calculation limitations.** `AMORDEGRC(1200,DATE(2008,7,1),DATE(2008,12,31),150,0.25,0.15)` raises `FormulaComplexityNotSupportedException` in Open XML. Use a stored Excel result or perform this calculation in Excel. In another known numerical difference, Excel returns `#NUM!` for `CHISQ.INV(0.95,10000000000)` while Open XML returns an estimated quantile. Use the Excel engine when that error behavior is part of the workbook contract. [AMORDEGRC](https://support.microsoft.com/en-us/excel/functions/amordegrc-function) · [CHISQ.INV](https://support.microsoft.com/en-us/excel/functions/chisq-inv-function)
- **Ordinary formulas that return a range.** For `=Inputs!A1:C1` stored as an ordinary formula in column B, Open XML calculates the value of `Inputs!B1` by implicit intersection. In column D the same formula returns `#VALUE!`. A merged destination uses the address of its anchor cell. A range passed to an aggregate such as `SUM(Inputs!A1:C1)` retains all its cells. Ordinary formulas apply the same rule when a scalar function such as `ABS`, `ACOS`, or `ISNUMBER` receives a direct range argument. The conditions of `IF` and scalar inputs of `VLOOKUP` and `HLOOKUP` also intersect in ordinary formulas. For example, `=ABS(Inputs!A1:C1)` in column B uses `Inputs!B1`. `SUMPRODUCT` evaluates its argument expressions as arrays, so `=SUMPRODUCT(ABS(Inputs!A1:C1))` adds the absolute values of all three cells. A standalone array constant in an ordinary formula, such as `={1,2}`, yields its first element. Store a dynamic-array formula to request spill output. [Excel implicit intersection](https://support.microsoft.com/en-us/office/implicit-intersection-operator-ce3be07b-0101-4450-a24e-c1c999be2b34)
- **Text functions and criteria arrays.** In a dynamic or legacy array formula, functions such as `LEFT`, `RIGHT`, `EXACT`, and `REPT` evaluate each input position. For example, `=LEFT(A1:A3,1)` produces one result per row. `=COUNTIF(A1:A10,C1:C3)` produces one count per criterion and keeps `A1:A10` as the search range. In array evaluation, `ROW(A1:B3)` returns the row numbers down a column and `COLUMN(A1:B3)` returns the column numbers across a row. Neither reads the cell values. Numeric functions such as `MOD` and `ROUND` also evaluate each array position. For example, `=MOD(A1:A3,2)` returns a remainder for each value. Use a dynamic array to spill the results or put the formula in `SUMPRODUCT` to aggregate them. A single text-array result can contain up to 16,777,216 characters in total. If the result exceeds that limit, evaluate smaller ranges. [Excel array evaluation](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2) [Excel COUNTIF](https://support.microsoft.com/en-us/excel/get-started/use-the-countif-function-in-microsoft-excel)
- **Legacy array formulas.** Open XML recalculates Ctrl+Shift+Enter formulas in their saved output range. A one-cell array formula `=ABS(Inputs!A1:A2)` returns the first result. If the same formula is stored in a fixed 3-by-2 output range, each source result fills its row and the third row contains `#N/A`. The stored range remains fixed when input values change. [Excel array formulas](https://support.microsoft.com/en-us/excel/guidelines-and-examples-of-array-formulas)
- **Date criteria.** Criteria functions interpret date text such as `">=2024-01-02"` as an Excel date serial. For example, `=COUNTIFS(A1:A10,">="&B1,A1:A10,"<="&B2)` counts numeric dates between the bounds when `B1` and `B2` contain ISO date text. Ordered numeric date criteria compare numeric cells. Equality also recognizes matching date text in the range. Date format interpretation follows the workbook's formula evaluation culture. Date and time components also accept date text, for example `=MONTH("2024-01-02")` returns 1 and `=HOUR("18:30:45")` returns 18. [Excel COUNTIFS](https://support.microsoft.com/en-us/excel/functions/countifs-function)
- **What-If Analysis data tables.** Open XML recalculates existing row-oriented, column-oriented, and two-input data tables. For example, a model formula `=2*H1+3*H2` produces 14 and 18 for substituted values of 1 and 3 in `H1` while `H2` is 4. Each scenario uses its own result cache and the original input cells keep their values. When the workbook uses Automatic Except for Data Tables, after-edit calculation reads the stored table results. Use `RecalculateAll()` to refresh those tables. Models that depend on another data table or iterative calculation need Excel. [Excel data tables](https://learn.microsoft.com/en-us/office/vba/api/excel.range.table)
- **Structured table references.** Use `=SUM(Sales[Amount])` for the data in one column, `=Sales[@Amount]` for the value in the formula's row, or `=MATCH("Amount",Sales[#Headers],0)` for the header position. References can also select a contiguous range such as `Sales[[Amount]:[Tax]]`. A table name or `Sales[]` refers to its data rows. `=SUM(INDIRECT("Sales[Amount]"))` also resolves the column from text. For a localized row specifier, use a direct formula such as `=ROWS(Sales[#Headers])`. Linked tables require the source workbook in the same formula session. For an unavailable source, recalculate while both workbooks are open or use the saved result. [Excel structured table references](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)
- **Pivot tables.** `GETPIVOTDATA("Sales",Report!A3,"Region","East")` reads the saved visible aggregate when `Report!A3` identifies a supported worksheet-based pivot table. After changing the source data, call `RefreshPivotTable` for a supported classic report before evaluating the formula. Reports that require Excel refresh can still be queried through their saved aggregates. The engine recognizes numeric months in saved month groups, the saved captions of grouped items and the saved value of a single-selection report filter when the formula asks for that item. Multi-selection report filters and OLAP pivots require a compatible pivot engine. [GETPIVOTDATA](https://support.microsoft.com/en-us/excel/functions/getpivotdata-function)
- **Linked workbooks.** For a formula such as `'[Rates.xlsx]Sheet1'!A1+1`, open the source and the dependent workbook in the same `ExcelFormulaSession` before recalculation. Open XML resolves the link from the workbooks in that session. A workbook with an unavailable source can still be used with its saved results.
- **Lotus 1-2-3 transition formula evaluation.** Open XML honors the worksheet property `transitionEvaluation` for arithmetic, comparisons, and implicit numeric and logical argument conversion. With `A1` set to 100 and `B1` set to the text `n/a`, `=SUM(A1:B1)-B1` returns 100 on a worksheet with the setting enabled. The same formula returns `#VALUE!` under standard Excel evaluation. The sheet that contains the formula controls the behavior, including when a reference points to another sheet. Explicit conversions such as `VALUE("12")` still parse the text. For a workbook that must work under either setting, use an explicit fallback if zero is intended, such as `=SUM(A1:B1)-IFERROR(VALUE(B1),0)`. [Excel transition formula evaluation](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.transitionexpeval)
- **Long-term loans.** `=RATE(360,-1000,175000)` calculates a monthly rate of approximately 0.00463160352695248. `=ROUND(RATE(360,-1000,175000)*12,4)` returns 0.0556. The initial guess remains relevant. For this loan a guess of 10 returns `#NUM!`. [RATE](https://support.microsoft.com/en-us/excel/functions/rate-function)

- **Bessel functions.** Open XML follows the worksheet approximation for `BESSELJ` and `BESSELY` in the tested argument range. For example, `=BESSELJ(0,0)` returns approximately 1.00000000283141, and `=BESSELY(0.25,0)` returns approximately -0.9315730314941617. The evaluator uses a general numerical routine for very high orders or very small nonzero arguments with order above one. Results in those cases can differ from Excel. [BESSELJ](https://support.microsoft.com/en-us/excel/functions/besselj-function) [BESSELY](https://support.microsoft.com/en-us/excel/functions/bessely-function)

### Prepare automatic calculation for interactive editing

With `CalculateOnCellEdit` enabled, Open XML records formula dependencies during calculation and builds a reverse index on demand for larger edits. An application can also opt in to preparing the index after a full calculation.

```csharp
if (prepareIndex)
    await workbook.PrepareReverseDependencyIndexAsync(cancellationToken);
```

The method builds the index from the recorded graph on a background task. Formula evaluation and writing formula results use the regular calculation path. If initial calculation was disabled, call `RecalculateAll()` through the application's workbook operation queue before preparing the index. Preparation can return `false` if the graph is incomplete, a dependency changes, or a workbook closes before publication. Edits and undo or redo operations that use the workbook APIs invalidate affected dependency information through the same engine paths.

### Choose a formula evaluation culture when opening workbooks

The German `FORMULATEXT` display table includes the ETS, cube and web function names verified in the [Excel language comparison](../tools/ExcelFunctionNames/README.md). For example, `IMAGE(A1)` displays as `=BILD(A1)`. The stored formula remains invariant. This display mapping does not fetch images, contact services or enable calculation of unsupported functions. See the [function catalog](../tools/excel-function-catalog.csv) for evaluator coverage and Microsoft references.

**Formula syntax** defines how you write function names, argument separators and numeric literals. Use invariant formula text such as `SUM(1.5,2)` with `WriteCellFormula`. Open XML stores the formula in invariant syntax. In a German Excel interface with standard German separators, the user enters the same formula as `=SUMME(1,5;2)`. [Excel FormulaLocal reference](https://learn.microsoft.com/en-us/office/vba/api/excel.range.formulalocal)

**Formula evaluation culture** determines how the evaluator interprets number and date text, formats results, and orders text in functions such as `SORT`. The following examples use identical invariant input syntax.

| Formula passed to the API | Evaluation with `de-DE` |
| --- | --- |
| `SUM(1.5,2)` | Returns the numeric value 3.5. The decimal point belongs to the formula syntax. |
| `"1,5"+0.5` | Returns the numeric value 2. The evaluator reads the quoted value as German number text. |
| `TRUE&1.5` | Returns `WAHR1,5`. The invariant evaluation culture returns `TRUE1.5`. |
| `AND("WAHR",TRUE)` | Returns TRUE. Direct text arguments use the localized Boolean spellings. Other text is skipped. For example, `AND("example",TRUE)` returns TRUE and `AND("example")` returns `#VALUE!`. |
| `TEXT(DATE(2031,3,9),"MMM")` | Returns `Mrz` as in German Excel. Lowercase `mmm` formats minutes and returns `00` for this serial. |
| `TEXT(DATE(2031,3,9),"MM/TT/JJJJ")` | Returns `03/09/2031`. The slash in the mask appears literally in the result. |
| `TEXT(45658,"d, yyyy")` | Returns `d45658, yyyy`. Use the German tokens `T` and `J` for the day and year. |
| `TEXT("4/7/2026","0")` | Returns `46207` after interpreting the input as 4 July 2026. Leading whitespace prevents the date conversion. |
| `FORMULATEXT(A1)`, with `SUM(1.5,2)` in A1 | Returns the localized text `=SUMME(1,5;2)`. `LookupCellFormula` still reads the stored formula `SUM(1.5,2)`. |
| `FORMULATEXT(A1)`, with `_xlfn.SINGLE(B1:B2)` in A1 | Returns `=@B1:B2`. Similarly, the saved expression `_xlfn.ANCHORARRAY(B1)` uses `B1#` in displayed formula text. |

`NPV` discounts the accumulated value by one period as Excel does. This order can affect the last digits when large positive and negative payments nearly cancel. [Excel NPV](https://support.microsoft.com/en-us/excel/functions/npv-function)

For dated cash flows, `XIRR` follows the reference Excel search precision for positive rates and for negative rates bracketed by the initial guess. For example, `=XIRR({-100,101.2345},{40000,40365})` returns approximately `0.012345001101493839`. When a negative rate lies beyond the first bracket, Open XML uses its own convergence rule and the last digits can differ. For example, `=XIRR({-100,94.2234},{40000,40365},-0.05)` is approximately `-0.057766` in both engines. [Excel XIRR](https://support.microsoft.com/en-us/excel/functions/xirr-function)

Worksheet comparison operators use Excel's 15-significant-digit numeric comparison. For example, `=16/9=1.77777777777778` returns TRUE. `=0=1E-16` returns FALSE because the comparison still distinguishes a small nonzero value from zero.

Open XML selects the first available evaluation culture in this order.

1. The `formulaEvaluationCulture` argument on the Open XML constructor for a file path, byte array or stream.
2. `ExcelDataOperationsOptions.FormulaEvaluationCulture`.
3. `ExcelFormulaSession.DefaultFormulaEvaluationCulture`, supplied through `options.FormulaSession`.
4. `CultureInfo.CurrentCulture`, captured from the thread that opens the workbook.

The evaluation culture is selected when the workbook opens and applies when formulas run. Recalculate the workbook to refresh saved formula results under the selected culture. The engine does not infer the culture from the file. For jobs that require repeatable locale-sensitive results, set a specific culture such as `de-DE`, or assign `CultureInfo.InvariantCulture` to `FormulaEvaluationCulture` to retain the former default. The old `FormulaCulture` option remains available as an obsolete alias.

```csharp
using System.Globalization;
using CompuMaster.Excel.ExcelOps;

var session = new ExcelFormulaSession(CultureInfo.GetCultureInfo("de-DE"));
var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    DisableCalculationEngine = false,
    FormulaSession = session
};
using var workbook = new OpenXmlExcelDataOperations(
    "Report.xlsx", ExcelDataOperationsBase.OpenMode.OpenExistingFile, options,
    formulaEvaluationCulture: CultureInfo.GetCultureInfo("en-US"));
```

The example evaluates `TRUE&1.5` as `TRUE1.5`. Omit the final argument to use the German session default and get `WAHR1,5`. For a comparison with desktop Excel, check the target Excel language and regional settings, including any separator overrides. See the [engine culture comparison](../README.md#formula-syntax-and-evaluation-culture-by-engine). [Excel separator settings](https://support.microsoft.com/en-gb/excel/change-the-character-used-to-separate-thousands-or-decimals)

Date and time text in arithmetic follows the formula evaluation culture and workbook date system. For example, `=--"1 April 2023"` yields `45017` in the 1900 system and `43555` in the 1904 system. Leading whitespace in date text gives `#VALUE!` in arithmetic. Use `DATEVALUE` for a date string with leading whitespace. Explicit implicit intersection works with `@` and `_xlfn.SINGLE`. For example, `=@A1:A10` in row 3 uses `A3`. [Implicit intersection](https://support.microsoft.com/en-us/excel/implicit-intersection-operator)

The range operator accepts reference-returning expressions such as `=SUM(A1:INDEX(A1:A10,5))` and repeated worksheet qualifiers such as `=SUM(Data!A1:Data!B2)`. Endpoints on different worksheets return `#VALUE!`. [Excel reference operators](https://support.microsoft.com/en-us/excel/using-calculation-operators-in-excel-formulas)

Whole powers use repeated squaring in worksheet formulas, as in the reference Excel build. For example, `=1.06^6` returns the binary value represented by `1.4185191122560006`. Rounding a decimal result such as `=ROUND(125.26,1)` returns the binary value nearest to `125.3`. [Excel ROUND](https://support.microsoft.com/en-us/excel/functions/round-function)

For positive bases, fractional powers use the natural logarithm and exponential. Small exponential arguments are evaluated with extra intermediate precision to reduce rounding differences in formulas that depend on the result. For example, an `EXP` result can affect a later subtraction of nearly equal values. [Excel EXP](https://support.microsoft.com/en-us/excel/functions/exp-function)

In legacy scalar formulas, a reference passed to a scalar argument uses the cell in the formula's row or column. For example, `=COMBIN(B1:B2,2)` in row 2 uses `B2`. Array formulas still evaluate the supplied range element by element. [Excel implicit intersection](https://support.microsoft.com/en-us/excel/implicit-intersection-operator)

A numeric date with a month and four-digit year, such as `=DATEVALUE("02/2025")`, refers to the first day of that month. A negative base accepts an exponent that is the reciprocal of an odd integer. For example, `=POWER(-32,1/5)` returns `-2` and `=POWER(-32,2/5)` returns `#NUM!`.

With precision as displayed enabled, a formula result of `0.00465` formatted as `0.00%` becomes `0.0047` before dependent formulas use it. With full precision enabled, dependent formulas receive the unrounded result.

Approximate `VLOOKUP` and `HLOOKUP` use the stored order in bounded complete key vectors. Sparse offline link data uses the available comparable keys. Sort the keys before using approximate matching. For example, `=VLOOKUP(3,{1,101;2,102;4,104;6,106;3,199;9,109},2,TRUE)` returns `102` in the reference Excel build. To find the exact key in this unsorted range, use `FALSE` in the fourth argument. [Excel VLOOKUP](https://support.microsoft.com/en-us/excel/functions/vlookup-function)

Arithmetic also recognizes grouped numbers, currency symbols and single percent suffixes in the formula evaluation culture. For example, `="12,5%"*8` returns `1` with `de-DE`. In that culture, `=VALUE("2.2025")` returns `22025` and `=DATEVALUE("2.2025")` returns the serial for 1 February 2025. [Excel arithmetic operators](https://support.microsoft.com/en-gb/excel/calculation-operators-and-precedence-in-excel)

The workbook option **Set precision as displayed** applies to supported number, currency, percentage and scientific formats. A formula returning `2.9892` in a cell with the format `0.00` supplies `2.99` to dependent formulas. Date and time serials retain full precision. Fraction formats and display-width effects are outside this calculation behavior. Open XML uses formatted precision when it reads numeric inputs during calculation. Recalculating a workbook preserves existing input cells in the file. [Excel calculation precision](https://support.microsoft.com/en-us/excel/change-formula-recalculation-iteration-or-precision-in-excel)

A workbook-scoped defined name with an explicit current-workbook qualifier, such as `[0]!TaxRate` in the XLSX formula, resolves in the current workbook. [Excel defined-name storage](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/a469e5f5-a102-49bd-9642-8a8e8aaf1623)

### Iterative financial functions

`RATE`, `YIELD` and `ODDFYIELD` can differ from desktop Excel in the last decimal places. The starting estimate and the stopping point in the iteration can affect the returned rate. For example, Open XML solves the coupon price equation by narrowing a bracket. Excel documents a Newton iteration for `YIELD` with more than one coupon period. If a report requires rates rounded to eight decimal places, apply that precision at the reporting boundary, for example `=ROUND(YIELD(DATE(2027,2,1),DATE(2042,1,1),0.055,123.45,100,1,3),8)`. [Excel RATE](https://support.microsoft.com/en-us/excel/functions/rate-function), [Excel YIELD](https://support.microsoft.com/en-us/excel/functions/yield-function), [Excel ODDFYIELD](https://support.microsoft.com/en-us/excel/functions/oddfyield-function)

### External workbook calculation policies

Select a policy when recalculating a workbook, a worksheet or a single cell.

| Policy | Source of external values |
| --- | --- |
| `PreferOpenWorkbooks` | Recalculates referenced formulas in a source already open in the same `ExcelFormulaSession`. Uses saved link values for closed sources. This is the enum's default value. |
| `UseCachedLinkValues` | Uses saved link values even if the source workbook is open. |
| `OpenLinkedWorkbooks` | Uses open sources and opens linked local workbook files as needed, including transitive sources. A missing local file raises `FileNotFoundException`. |

```csharp
var uses = workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks);
workbook.RecalculateSheet("Summary", OpenXmlExternalReferenceMode.UseCachedLinkValues);
workbook.RecalculateCell("Summary", 1, 1, OpenXmlExternalReferenceMode.OpenLinkedWorkbooks);
```

The parameterless `RecalculateAll()` and the other existing signatures retain their strict policy and require live external sources. Excel can ask whether to update links or follow saved refresh and trust settings. `PreferOpenWorkbooks` matches the setup used for comparison with Excel in which refresh of closed sources is disabled. [Excel workbook links](https://support.microsoft.com/en-us/excel/manage-workbook-links)

For `OpenLinkedWorkbooks`, relative paths are resolved from the workbook that contains the link. Open a workbook by file path to resolve its relative links. Automatically opened sources are read-only and close at the end of the calculation. A source opened by the application stays open. Automatic loading supports local file targets. External references assembled with `INDIRECT` still require an open source. Enable automatic opening only for workbooks whose links you trust.

The link cache supports scalar cells, bounded ranges, and sparse range operations such as `VLOOKUP` and `COUNTIF` over entire columns or `HLOOKUP` over entire rows. For example, `=VLOOKUP(32,'[1]Input'!A1:B65536,2,FALSE)` can read just the stored lookup keys when the external sheet cache permits omitted blank cells and contains fewer entries than the lookup column. The report records a sparse range read as `ExternalLinkRange`. It preserves numbers, text, booleans and Excel errors. Excel can omit a blank cell from a saved external worksheet cache. For example, `=ISBLANK('[1]Input'!A1)` returns `TRUE` if `A1` is omitted from a cache for `Input` with no refresh error. The explicit policies report these reads as `ExternalLinkBlank`. A missing sheet cache or an unusable value raises `FormulaComplexityNotSupportedException`. Operations that need external workbook metadata require a live source. The returned report includes dependent results, and the workbook remains marked for recalculation when the run uses cached inputs. [External sheet data](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.externalsheetdata)

In desktop Excel, conditional aggregates such as `COUNTIFS` and `SUMIF` return `#VALUE!` when a required range belongs to a closed workbook. `PreferOpenWorkbooks` follows that behavior. For example, `=SUMIF('[1]Input'!A1:A5,">0")` returns `#VALUE!` if the source is closed. Choose `UseCachedLinkValues` to evaluate it with saved source cells or `OpenLinkedWorkbooks` to evaluate it with live source cells. [Excel closed workbook criteria](https://support.microsoft.com/en-us/excel/how-to-correct-a-value-error-in-the-sumif-sumifs-function)

### Excel worksheet errors and saved circular results

Use the workbook recalculation overload to select the Excel fallbacks explicitly. Set `DisableInitialCalculation = true` when opening a workbook that needs these fallbacks on its first calculation.

```csharp
var affected = workbook.RecalculateAll(
    OpenXmlExternalReferenceMode.PreferOpenWorkbooks,
    OpenXmlCalculationCompatibility.ExcelWorksheetErrors |
    OpenXmlCalculationCompatibility.PreserveCircularResults);
```

- `ExcelWorksheetErrors` returns `#REF!` when a closed linked workbook has no usable value, and `#NAME?` for a function name absent from the Excel catalog and the session registrations. For example, `=IFERROR('[1]Input'!A1,"Unavailable")` returns `Unavailable` if the linked value cannot be read. A cataloged function such as `FORECAST.ETS` still raises `FormulaComplexityNotSupportedException` when the engine does not implement it. With `OpenLinkedWorkbooks`, a missing required file still raises `FileNotFoundException`.
- When Excel reads an XLSX formula containing `CONCAT("a","b")` without its stored prefix, it returns `#NAME?`. The `ExcelWorksheetErrors` option follows that behavior. Write `_xlfn.CONCAT("a","b")` in the XLSX formula to get `ab` in both engines. The default Open XML evaluator also accepts the unprefixed spelling. [Excel CONCAT](https://support.microsoft.com/en-us/excel/functions/concat-function)
- `PreserveCircularResults` retains caches for formulas in a non-iterative cycle. For example, if `A1` evaluates to 84 with `=IF(D1=0,84,A1+1)` while `D1` is zero, changing `D1` to 1 retains 84. Without a saved value, the engine stores empty text. Clearing formula caches removes the values available to retain. Active workbook iteration still uses the workbook iteration settings. [Excel circular references](https://support.microsoft.com/en-us/excel/remove-or-allow-a-circular-reference-in-excel)

The existing overloads retain their strict handling of missing links and unregistered functions. They still raise `CircularReferenceException` for non-iterative cycles. The report identifies unavailable links, circular formulas with or without retained values, and dependent results. The workbook remains marked for recalculation. To retain the results in an output file, call `SaveCopyAs` with `recalculateWorkbook: false` and `SaveOptionsForDisabledCalculationEngines.NoReset`.

### Whole-column expressions and references across sheets

Common expressions within `MIN`, `MAX`, `MEDIAN`, `SUMPRODUCT`, `LOOKUP`, and `UNIQUE` can evaluate whole columns by processing saved cells and accounting for omitted rows. For example, `=SUMPRODUCT((A:A="Closed")*B:B)` sums the matching amounts without allocating entire columns. A formula that needs a dense result or exceeds the populated-cell limit still raises `FormulaComplexityNotSupportedException`.

Use `=SUM('January Sales:March Sales'!B2)` to include the worksheets between the endpoints in workbook order. Put both sheet names inside a single pair of quotes when either name contains spaces. The space reference operator intersects ranges and unions. For example, `=SUM(A1:C4 B2:D5)` sums `B2:C4`. The range operator accepts unions on the same worksheet. `=SUM((A1,A2):A3)` sums `A1:A3`. [Excel 3-D references](https://support.microsoft.com/en-us/excel/create-a-3-d-reference-to-the-same-cell-range-on-multiple-worksheets)

A saved `_xlfn.ANCHORARRAY(A1)` reference, displayed as `A1#`, can refer to a scalar formula in `A1`. A constant cell still gives `#REF!`. A saved LAMBDA parameter marked `_xlop.` may be omitted. For example, `=LAMBDA(x,_xlop.extra,IF(ISOMITTED(extra),x,extra))(10)` returns 10.

### Reusing a locally saved formula result

Use `RecalculateAllWithCachedExternalReferences(allowSavedFormulaResults: true)` if whole-formula fallback is acceptable when a live source and the required link data are unavailable.

```csharp
var uses = workbook.RecalculateAllWithCachedExternalReferences(allowSavedFormulaResults: true);
foreach (var use in uses)
    Console.WriteLine($"{use.Cell} {use.Source} {use.SourceWorkbook} {use.SourceCell}");

workbook.SaveCopyAs("offline.xlsx", false,
    ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset);
```

For example, if `B2` contains `='[1]Input'!A1+A2`, stored external data lets Open XML recalculate the expression using the current local `A2`. If that link value is absent and `allowSavedFormulaResults` is true, `B2` may reuse its entire saved result. In that case a change to `A2` is also absent from the reused result. A formula like `=B2+1` is freshly evaluated and reported with `B2` as its precedent. The returned report distinguishes those cases. Save and record the report together when the provenance matters. A run that used cached inputs leaves the workbook marked for recalculation with its original sources. [Excel workbook links](https://support.microsoft.com/en-us/excel/manage-workbook-links)

## Workbook operations and output

- **Saved worksheet selection.** Some older workbooks store `-1` for the active sheet or the first visible tab. `SelectSheet("Report")` replaces these placeholders with the selected worksheet's valid position when the workbook is saved.
- **Last worksheet.** Removing the last worksheet from a workbook can leave Open XML with an empty worksheet collection. Add a worksheet before saving if the application needs a specific name or contents. Saving an empty workbook creates a blank worksheet so the file opens again in Excel.
- **Clearing and copying worksheet content.** `ClearSheet("Report")` removes the cell contents, styles and conditional formatting while keeping the worksheet's row heights and column widths. Copying a source sheet into an existing target with `CopySheetContent` replaces its conditional formatting and maps classic differential formats into the target workbook. For example, a source rule `$A1>5` applied to `A1:A4` keeps that formula and range. Worksheet extensions that combine conditional formatting with other features still need Excel. Clearing the sheet also removes cell notes. Copying cell content copies the source notes and retains the destination's print area, page setup, manual page breaks, and headers and footers with their pictures. For example, copying cells from a report with a manual break before row 6 and a center header picture retains the target's own breaks and picture. Use `CopySheet` to copy headers, footers, and their images on supported worksheets.
- **Default formula binding for worksheet content copies.** Open XML uses `CopySheetContentFormulaMode.ExcelCompatible` when the caller omits the mode or passes `EngineDefault`. This changes the previous default. In a copy of the `Report` cells to another workbook, `=A1` reads from the receiving sheet, while `=Report!A1`, `=Rates!A1`, and `=SUM(Jan:Mar!A1)` link back to the source workbook. A link to the destination becomes local. Links used only on other source sheets are skipped. Supported unqualified defined names reuse destination definitions or import required source definitions. An imported name's reference to its own sheet follows the copy. A string such as `"Rates!A1"` inside `INDIRECT` stays as written. Open XML needs a saved source or a shared workbook session to create a source link. External sheet spans are stored for use in Excel and have limited Open XML recalculation support. Structured references, sheet-qualified and external workbook defined names, and calls that require importing a source-defined function raise `NotSupportedException` before the destination is changed. Use Excel's native cell copy for those cases.
- **Retaining the previous Open XML binding.** Pass `CopySheetContentFormulaMode.PreserveFormulas` to keep qualifiers such as `Rates!A1` and name operands as written. They resolve in the destination workbook. Supported explicit workbook links still retain their binding and link indices are remapped as needed.
- **Mapping formula references in copied cell content.** Use the `CopySheetContent` overload with `sheetNameMap` to bind direct worksheet references to explicit destination names in Open XML. For example, copy `Report` to `Next Report` with `source.CopySheetContent("Report", target, "Next Report", CopySheetOption.TargetSheetMustExist, new Dictionary<string, string> { ["Rates"] = "Next Rates" })`. The formula `=Rates!$A$1*2` becomes `='Next Rates'!$A$1*2`, and a qualified reference to `Report` follows the copy to `Next Report`. Unqualified references stay local to the destination sheet. Reuse the map for related copies and create all referenced destination sheets before recalculating. Supported links to third-party workbooks retain their original binding. For cell formulas and conditional formatting, unmapped source worksheets, defined names, three-dimensional references, structured references, and `INDIRECT` cause the mapped copy to fail before the target sheet changes.
- **Writing dates.** `WriteCellValue("Report", 0, 0, New DateTime(2026, 12, 1, 13, 30, 0))` stores a numeric Excel date serial using the workbook's 1900 or 1904 date system. A General cell gets a date or time number format. Explicit number formats, for example `0.00`, are retained. The format chosen for a General cell uses an invariant XLSX format code.
- **Reading shared formulas.** Use `LookupCellFormula` for the effective formula at each cell address. If B1 stores the shared anchor `A1*2`, a lookup of the follower B2 returns `A2*2`. Relative references shift and absolute references remain fixed. This replaces the earlier behavior that returned an empty string for a follower. Use `LookupStoredCellFormula` to inspect the raw XLSX text. Formula lookup leaves the stored group intact. Use the cell-value and error lookup APIs for calculated results.
- **Editing grouped formulas.** Writing to a shared-formula cell, for example `WriteCellValue("Report", 1, 2, 7)`, leaves the other formulas and their references intact. You can also overwrite a single-cell Ctrl+Shift+Enter array. Clear an entire multi-cell legacy array or What-If Analysis data-table output with `ClearCells(New ExcelRange("Report", "C2:C5"))`. A partial clear or a single-cell write inside either multi-cell group raises `NotSupportedException`.
- **Structural edits with fixed references.** `AddRow("Data", 1, 1, False)` inserts a row before row 2. A formula `=B2` in `C3` moves to `C4` and still reads `B2`, which is now blank. `True` updates that formula to `=B3` so it follows the moved input. `False` also keeps defined names, print titles, chart source formulas and references in attached workbooks at their original addresses. Worksheet geometry such as table bounds and drawing placement still follows the edit. Shared formulas on the edited worksheet may be expanded to preserve each cell's original resolved formula. Existing formula results, linked chart caches on save, and saved source data in incoming links of attached workbooks are invalidated. Open XML applies its structural compatibility checks in both modes. See the [structural edit guide](README.md#structural-edits).
- **Partial cell deletions.** Deleting `B2` and shifting left shortens a reference to `B2:B3` to `B3:B3`. This also applies to direct links in workbooks attached to the same session. Deleting `B3` and shifting left for a reference to `B2:B5` keeps the original range bounds, as in Excel.
- **Print titles.** With `updateFormulasAndReferences := True`, whole-row and whole-column edits adjust the corresponding component of the sheet-local `_xlnm.Print_Titles` name. An edit before the title band moves it. Inserting within a band expands it, and deleting part of a band shortens it. For example, with repeat columns `B:E` and repeat rows `2:5`, inserting columns before `C` and rows before `3` with a count of two expands the bands to `B:G` and `2:7`. Deleting `C:D` and `3:4` from the original setup shortens them to `B:C` and `2:3`. Deleting an entire band saves `#REF!` for that component, as Excel does. Edits after a band and partial cell shifts leave the title bounds unchanged. Titles on other worksheets keep their own bounds.
- **Structural edits.** If a deletion selection consists entirely of hidden columns and a table filter is active, Open XML raises `StructuralReferenceCompatibilityException` before changing the workbook. Clear the filter or set `AllowKnownStructuralReferenceDifferences = True` in the options before opening a workbook that requires the Open XML behavior. See the [structural edit guide](README.md#structural-edits).
- **Embedded worksheet media in HTML.** A picture crossing the first exported column is clipped at the left edge, and a linked-only picture raises `NotSupportedException` when selected. Embed a supported raster image in Excel or choose `HtmlPictureOutputMode.Omit` to export the grid without pictures. Charts use the Open XML renderer, whose chart types and visual differences are documented separately. See the [HTML media guide](html-export-media.md).
- **Chart-sheet HTML selection.** `ChartOutputMode` now controls worksheet charts in workbook exports. To write selected chart sheets as separate files, set `ExportChartSheets = true` and `ChartSheetOutputMode = HtmlChartOutputMode.Files`. Use `ExportChartSheets = false` to exclude them, or set `ChartSheetOutputMode = HtmlChartOutputMode.Omit` to keep their empty sections.
- **HTML export limits.** A worksheet or workbook export raises `HtmlExportLimitExceededException` if its grid or output exceeds the shared budget. For example, a full worksheet export of a 500 by 250 rectangle exceeds the default worksheet limit, even if most positions are blank. Export a smaller range or supply a larger budget for trusted workbooks. See the [HTML export resource limits and example](../README.md#html-export-resource-limits).
- **HTML export.** When a formula result is missing, the default export raises `MissingCalculatedCellValueException`. Set `HtmlSheetExportOptions.MissingFormulaResultText = "#Value?"` to show a visible marker, or enable calculation and select `FormulaCalculationMode.CalculateIfMissing` to calculate missing values. See the [HTML export examples](../README.md#missing-formula-results-in-html).

## External-data connections and workbook services

`GetWorkbookExternalData` lists workbook connection IDs and refresh settings, their query-table bindings, and the presence of Power Query, an embedded Data Model or embedded worksheet objects. It inspects saved package metadata. For example, identify an existing connection by name, then call `SetWorkbookConnectionRefreshOptions(id, refreshOnLoad: false, refreshIntervalMinutes: 0)` to turn off those requests in the file. The query table has its own saved refresh settings. Excel and the provider interpret the two sets of properties when the workbook opens. [Open XML connection properties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.connection)

| Workbook feature | What the editor can use | Runtime for fresh results or interactive operations |
| --- | --- | --- |
| Workbook formula links | Existing local link metadata, supported linked references and saved results. | The engine can open linked workbooks when the calling application enables that calculation policy. Excel or an application provider supplies other external values. |
| Connections and query tables | Saved connection metadata, loaded sheet cells, and existing query table bindings. Ordinary saves preserve provider records. | A supported Excel version, the relevant ODBC or OLE DB driver or other provider, network access where needed, and the user's authorized data-source credentials. |
| Power Query | Source identification from the mashup provider or the embedded custom XML package. Ordinary saves retain query definitions. | Power Query in a supported Excel version or another host with a compatible M runtime. Connector availability, privacy settings and authentication depend on the host. |
| Power Pivot, Data Model and OLAP | Embedded model and connection parts, saved worksheet values and cached results of CUBE formulas. | Excel with Power Pivot or the appropriate model or OLAP engine, plus access to the underlying model and provider. |
| Embedded OLE objects and controls | Detects worksheet objects and preserves existing relationships through ordinary saves. Extract supported embedded pictures with the picture API. | Excel and the object's registered application or control host. |
| Office Scripts, add-ins and coauthoring | Workbook cells and stored artifacts exposed by the file format. | Excel or a supported service session, with the add-in host or Microsoft 365 storage and identity required by the feature. |

For a workbook with a saved CUBE result, use `UseCachedValueOnly` to read the result, and save with `NoReset` and recalculation disabled to retain it. To produce a fresh result, use Excel or a model-specific provider, then save the computed workbook. An application can write already retrieved records into a worksheet and use the local PivotTable APIs. [Power Query hosts and connectors](https://support.microsoft.com/en-us/excel/power-query-data-sources-in-excel-versions) · [Power Pivot providers](https://support.microsoft.com/en-us/excel/get-data-using-the-power-pivot-add-in) · [Excel Data Model packaging](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2e8ec4ac-000c-46e0-a1a7-8f7cb5b4e862)

Use Excel's Strict save format when every output part must conform to Strict XLSX. Use a binary-format converter for BIFF or XLSB inputs. For workbook automation that depends on a desktop or cloud host, use the matching Excel runtime. The headless editor provides file operations and its supported formula evaluator. [Excel file formats](https://support.microsoft.com/en-gb/excel/file-formats-that-are-supported-in-excel) · [Office Scripts and VBA](https://learn.microsoft.com/en-us/office/dev/scripts/resources/vba-differences) · [Excel coauthoring](https://support.microsoft.com/en-gb/excel/get-started/collaborate-on-excel-workbooks-at-the-same-time-with-co-authoring)

## VBA and Excel 4.0 macros

Open XML edits the workbook package. To run existing VBA or Excel 4.0 (XLM) code, open the workbook in desktop Excel with the applicable macro settings. For a headless application, port the logic to .NET and choose how to invoke it based on what the original code does. [VBA worksheet functions](https://support.microsoft.com/en-us/excel/create-custom-functions-in-excel) · [VBA macro triggers](https://support.microsoft.com/en-us/excel/run-a-macro-in-excel) · [Excel 4.0 macros](https://support.microsoft.com/en-au/excel/working-with-excel-4-0-macros)

### Preserve or remove macro content

| Input and destination | Open XML behavior |
| --- | --- |
| A VBA workbook saved as `report.xlsm` or `report.xltm` | The macro-enabled format preserves the VBA project. Call `RemoveVbaProject()` to omit it on the next save. |
| A VBA workbook saved as `report.xlsx` or `report.xltx` | The macro-free format omits the VBA project. Worksheet formulas that call the old functions can still need a .NET implementation for recalculation. |
| An XLM workbook saved as `report.xlsm` or `report.xltm` | Open XML can carry the macro sheets through when saving the package. Execution remains an Excel operation. |
| An XLM workbook saved as `report.xlsx` or `report.xltx` | Open XML rejects the save with `NotSupportedException`. Use a macro-enabled destination or prepare a new macro-free template after migrating the XLM workflow. |

For example, this makes a macro-enabled copy and preserves the existing formula results for use in Excel. Passing `recalculateWorkbook:=False` lets the copy retain previously saved results, which may be stale after input edits.

```vbnet
workbook.SaveCopyAs("report.xlsm",
    recalculateWorkbook:=False,
    cachedCalculationsOption:=ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
```

`HasVbaProject` reports the presence of a VBA project. Use the XLM save rule above for workbooks with macro sheets, which are separate package parts.

### Port actions and event handlers

An event handler such as `Workbook_Open`, a button macro, or an XLM macro-sheet routine can perform actions. Port the actions to an application method and invoke it at the equivalent point in the application workflow. For example, if a workbook-open macro writes a status into `Inputs!A1`, call this method after opening the workbook.

```vbnet
Private Sub InitializeReport(workbook As OpenXmlExcelDataOperations)
    workbook.WriteCellValue("Inputs", 0, 0, "Ready")
End Sub
```

Keep that method in the application's open or command workflow. A worksheet can use the function registration described below when it needs a calculated result.

### Replace legacy native calls

A legacy macro sheet can use `CALL(A1,B2)` to invoke a native function with the registration ID in `A1`. `REGISTER.ID` can obtain that ID. Open XML reports native `CALL` and `REGISTER.ID` evaluation as unsupported. For a scalar calculation such as a rebate, migrate the old call to a worksheet formula such as `=REBATE(B2)` and register its .NET implementation. For a call that performs an action, port it to the application workflow. Use Excel with the original add-in when the workbook must run the legacy call as written. [CALL](https://support.microsoft.com/en-us/excel/functions/call-function) · [REGISTER.ID](https://support.microsoft.com/en-us/excel/functions/register-id-function)

## Application-defined worksheet functions

A cell formula such as `=REBATE(B2)` calls a function that returns a value. Port the original VBA function to .NET, register it under the same name, and pass the session when opening the workbook. The example calculates 25 when `B2` is 250.

```vbnet
Imports CompuMaster.Excel.ExcelOps
```

```vbnet
Dim session As New ExcelFormulaSession()
session.RegisterFunction("REBATE",
    Function(context, arguments)
        If arguments.Count <> 1 OrElse arguments(0).Kind <> ExcelFormulaValueKind.Number Then
            Return ExcelFormulaValue.FromError("#VALUE!")
        End If
        Return ExcelFormulaValue.FromNumber(CDbl(arguments(0).Value) * 0.1)
    End Function)

Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
    .DisableCalculationEngine = False,
    .FormulaSession = session
}

Using workbook As New OpenXmlExcelDataOperations(
    "report.xlsm", ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
    workbook.RecalculateAll()
End Using
```

The callback receives the typed scalar arguments and a context containing the workbook, worksheet, and formula cell. It can read cells in workbooks in the same session during the call. The callback returns a scalar value or an Excel error. Supply the registration whenever a workbook is opened for fresh calculation. The saved file stores the formula and the calculated result, so another reader can use the saved result. For fresh calculation in Excel, supply an equivalent Excel-side function, such as the original VBA function in a macro-enabled workbook. [Excel worksheet functions written in VBA](https://support.microsoft.com/en-us/excel/create-custom-functions-in-excel)

## Real-time data (RTD)

Both Open XML routes use the Excel formula syntax. The example uses a fictional provider identifier. The two topics select the temperature for Hall 1.

```excel
=RTD("Example.SensorRtd",,"Hall1","Temperature")
```

The second argument is the server name. Leave it empty for a local Windows server. When Excel and Open XML use the same installed server, the workbook can use the same formula in both. [RTD formula](https://support.microsoft.com/en-us/excel/functions/rtd-function) · [RTD COM server interface](https://learn.microsoft.com/en-us/office/vba/api/excel.irtdserver)

### Use a local Windows COM server

Install and register the RTD server using the provider's installer. Allow its `ProgID` in the application before opening the workbook. This controls which locally installed COM servers a workbook can activate.

```vbnet
Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
    .DisableCalculationEngine = False,
    .CalculateOnCellEdit = True,
    .AllowedNativeRtdProgIds = New String() {"Example.SensorRtd"}
}

Using workbook As New OpenXmlExcelDataOperations(
    "sensors.xlsx", ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
    workbook.RecalculateAll()
    ' Read cached formula results or export the workbook while it is open.
End Using
```

The first calculation subscribes to the topics. The adapter receives server notifications and retrieves the changed values. With `CalculateOnCellEdit = True` and the workbook set to automatic calculation, changed data schedules a calculation pass that updates dependent formulas. With automatic calculation disabled, call `RecalculateAll()` to use the latest received values. Topic subscriptions are shared within the workbook. If a formula changes from Hall 1 to Hall 2, the Hall 1 subscription is released at workbook close. If a background calculation raises an exception, Open XML reports it through `System.Diagnostics.Trace` and retains the previous results.

The native adapter supports local Windows COM servers. A formula such as `RTD("Example.SensorRtd","other-host","Hall1","Temperature")` requires an application provider. Open XML raises `FormulaComplexityNotSupportedException` when native activation is unavailable on the platform, the local `ProgID` is outside the allowed list, or the formula requests a remote COM server. An allowed server that is unavailable returns `#N/A`. Use an application provider if the COM implementation requires services from a running Excel application.

### Use an application data provider

Register only the identifier that the application owns. Other `RTD` formulas in the workbook can use other registered providers, or allowed local COM servers on Windows.

```vbnet
Imports System.Collections.Concurrent
Imports CompuMaster.Excel.ExcelOps
```

```vbnet
Dim latest As New ConcurrentDictionary(Of (String, String), Double)()
latest(("Hall1", "Temperature")) = 21.4

Dim session As New ExcelFormulaSession()
session.RegisterRtdProvider("Example.SensorRtd",
    Function(context, arguments)
        If arguments.Count <> 4 OrElse
           arguments(2).Kind <> ExcelFormulaValueKind.Text OrElse
           arguments(3).Kind <> ExcelFormulaValueKind.Text Then
            Return ExcelFormulaValue.FromError("#VALUE!")
        End If
        Dim topic = (CStr(arguments(2).Value), CStr(arguments(3).Value))
        Dim value As Double
        If latest.TryGetValue(topic, value) Then Return ExcelFormulaValue.FromNumber(value)
        Return ExcelFormulaValue.FromError("#N/A")
    End Function)

Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
    .DisableCalculationEngine = False,
    .FormulaSession = session
}

Using workbook As New OpenXmlExcelDataOperations(
    "sensors.xlsx", ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
    workbook.RecalculateAll()
    latest(("Hall1", "Temperature")) = 22.0
    workbook.RecalculateAll()
End Using
```

The callback receives the `ProgID`, server argument and all topics in formula order. The same code works on Windows, Linux and macOS. For a live source, replace the sample assignments with updates from the application. The registration is evaluated on automatic calculation passes. An update to the application's data source needs to request recalculation when the workbook must reflect the change immediately.

Open XML checks `RegisterRtdProvider` for the specific `ProgID` first, the existing session-wide `RegisterFunction("RTD", …)` second, and the allowed native Windows server third. If an existing session-wide function should yield to native providers, migrate it to one registration per `ProgID`. Use `RemoveRtdProvider` to remove a specific application registration.

## Format worksheet cells and layout

Use the optional `IExcelWorksheetFormatting` interface to format a range, including blank cells. The supplied properties modify the existing style and leave the cell values and formulas in place. Number format strings use Excel file syntax.

```csharp
using System.Drawing;
using CompuMaster.Excel.ExcelOps;

IExcelWorksheetFormatting formatting = workbook;
formatting.ApplyCellFormatting(new ExcelRange("Sheet1", "A1:D1"), new ExcelCellFormatting
{
    Bold = true,
    FillColor = Color.LightSteelBlue,
    OutsideBorder = new ExcelCellBorder(ExcelBorderLineStyle.Thin)
});
formatting.ApplyCellFormatting(new ExcelRange("Sheet1", "D2:D25"), new ExcelCellFormatting
{
    NumberFormat = "0.00"
});
formatting.SetColumnWidth("Sheet1", 3, 14);
formatting.SetRowHeight("Sheet1", 0, 24);
```

The formatting applies to the XLSX output. The HTML exporter displays the style properties listed in the [engine guide](README.md).

### Preview conditional cell formatting

Pass `showConditionalFormatting: true` to apply classic cell-value rules with literal operands to the viewport. For example, a rule on `A1:A30` that compares the cell value with the number `10` can change the fill or font color of cells whose stored value exceeds 10. The preview uses cached formula results when available. It applies the rule order and the **Stop If True** setting.

```csharp
var preview = workbook.ReadWorksheetPreview("Summary", 0, 0, 30, 8, showConditionalFormatting: true);
```

Formula-based rules, data bars, color scales, and icon sets require other views. If an applicable preview rule cannot be evaluated, the affected cell displays its base style. If a rule has an unreadable range such as `#REF!`, the viewport uses base styles. Use `GetDisplayedCellFormatting` to inspect styles supported by the full classic-rule evaluator, or open the workbook in Excel for rules outside engine coverage. The overload without `showConditionalFormatting` displays stored styles.

### Read, copy, and customize styles

Read a stored style with `GetCellFormatting`. The returned properties include inherited row and column styles. Read `FontStyleColor`, `FillStyleColor`, or a border's `StyleColor` to distinguish RGB, indexed and design colors and retain Excel's tint value. `CopyCellFormatting` transfers all stored formatting, including properties outside the typed patch. It also maps style records into a destination workbook.

```csharp
var source = new ExcelCell("Report", "B2", ExcelCell.ValueTypes.All);
var header = new ExcelRange("Summary", "B1:F1");
template.CopyCellFormatting(source, result, header, preserveThemeReferences: true);
var before = result.GetThemeColors()[ExcelThemeColorSlot.Accent1];
result.SetThemeColors(new Dictionary<ExcelThemeColorSlot, Color>
{
    [ExcelThemeColorSlot.Accent1] = Color.ForestGreen
});
result.ApplyCellFormatting(header, new ExcelCellFormatting
{
    BottomBorder = ExcelCellBorder.FromStyleColor(
        ExcelBorderLineStyle.Medium, new ExcelStyleColor(ExcelThemeColorSlot.Accent1, -0.15)),
    Underline = ExcelFontUnderline.Single
});
```

By default, copying between different designs resolves the source colors to keep their appearance. Pass `preserveThemeReferences: true` to use the destination palette. `SetThemeColors` changes the specified slots and preserves existing palette references. Fixed RGB colors keep their values. Use `CopyWorkbookThemeFrom` to apply the palette, fonts and effects of another workbook. Theme definitions that depend on separate parts require an already prepared template. [Excel design colors and fonts](https://support.microsoft.com/en-us/office/foundations-experiences/change-a-theme-and-make-it-the-default-in-word-or-excel)

Use `AddNamedCellStyle` to derive a named style from a cell, `ApplyNamedCellStyle` to assign it to a range, and `GetCellStyleName` to inspect the association. Rename or remove custom style names with `RenameNamedCellStyle` and `RemoveNamedCellStyle`. The style records used by existing cells remain available after removing a custom name.

### Edit sheet views and print settings

Use `SetWorksheetTabColor` with an `ExcelStyleColor` to give a tab a fixed RGB or design color. `CopySheet` and `MoveSheet` preserve the tab color settings. An RGB tab keeps its color. A theme-based tab keeps its palette slot and tint, so its appearance follows the destination workbook's effective palette. Replacing the content of an existing sheet with `CopySheetContent` keeps that sheet's tab color. Use `SetFrozenPanes("Summary", 2, 1)` to freeze two rows and the leftmost column. The zoom, gridlines, row and column dimensions, and outline methods operate on stored worksheet settings. These view methods target the first workbook window by default.

```csharp
result.SetWorksheetPrintSettings("Summary", new ExcelWorksheetPrintSettings
{
    PrintArea = "Summary!$A$1:$H$40",
    PrintTitles = "Summary!$1:$2,Summary!$A:$A",
    Landscape = true,
    FitToPage = true,
    FitToWidth = 1,
    FitToHeight = 0,
    Header = "&CQuarterly Report",
    Footer = "&RPage &P",
    RowBreaks = new[] { 20 }
});
```

Print areas and titles use stored Excel formula syntax. Set `FirstPageHeader`, `FirstPageFooter`, `EvenPageHeader`, and `EvenPageFooter` for page variants. Enable `DifferentFirstPage` or `DifferentOddAndEvenPages` to use the corresponding variant. Use an empty string to remove individual header or footer text.

Use `SetSplitPanes("Summary", 72, 48, "D5")` for independently scrollable panes. The API uses the positions saved in the view, in points, including the heading area. Excel's window automation can report different distances from the edge of the grid. Two zero distances clear the split or freeze. The pane methods target the first workbook window. [Excel print areas](https://support.microsoft.com/en-us/excel/set-or-clear-a-print-area-on-a-worksheet)

`GetWorkbookViews` lists saved windows and their active sheets. Select a sheet or set zoom for a specific window with `SelectSheetInWorkbookView` or the indexed `SetWorksheetZoom` overload. `GetCustomWorkbookViews` lists the named snapshots, their active sheets, and the worksheets whose settings are stored. Use Excel to create or activate a named custom view. Excel's cloud Sheet Views depend on an Excel session and supported storage. [Excel custom views](https://support.microsoft.com/en-us/excel/create-apply-or-delete-a-custom-view) · [Excel Sheet Views](https://support.microsoft.com/en-us/excel/create-and-manage-sheet-views-in-excel)

#### Group rows and columns

Use inclusive zero-based detail bounds with `GroupRows` and `GroupColumns`. Leave the summary row or column outside the grouped interval. Group a smaller interval to create another level. Excel stores consecutive detail at the same depth as one group unless a summary separates the intervals.

```csharp
result.GroupRows("Summary", 2, 8);
result.GroupRows("Summary", 2, 4);
result.ShowRowOutlineLevels("Summary", 2);
result.SetRowGroupCollapsed("Summary", 2, 8, true);
result.SetRowGroupCollapsed("Summary", 2, 8, false);
result.UngroupRows("Summary", 2, 4);
```

Use the corresponding column methods or `ClearRowOutline` and `ClearColumnOutline` to remove the outline from one axis. `ShowRowOutlineLevels` and `ShowColumnOutlineLevels` accept Excel's displayed depths from 1 through 8. `SetWorksheetOutlineSettings` controls summary placement and the symbols in the first workbook view. Expand collapsed groups on an axis before changing where its summaries sit.

Read the current summary options with `GetWorksheetOutlineSettings` and inspect the saved summary markers with `GetRowOutlineCollapsedMarker` or `GetColumnOutlineCollapsedMarker`.

An XLSX row or column has a single stored hidden flag. When an outline hides a dimension, its previous manual visibility cannot always be recovered. The engine retains hidden flags outside collapsed groups. It retains row visibility from supported filters when expanding a group and keeps collapsed outline rows hidden when setting or clearing those filters. Expanding rows within other active filters requires a supported filter evaluation. Groups that share a summary cell have a single collapsed marker in the file. Expand a group before independently collapsing another group with the same summary.

Inserting a whole row or column between two detail positions inherits their common outline depth. Excel inserts a visible dimension even inside a collapsed group. Copying a supported worksheet preserves its row and column groups, stored sort and AutoFilter, including remapped color styles in the destination workbook. The structural edit engine currently rejects row and column shifts on a worksheet with a saved worksheet filter or sort. See the [structural edit guide](README.md#structural-edits).

`ApplyAutomaticWorksheetOutline` recognizes adjacent `SUM` and `SUBTOTAL` formulas with a contiguous same-sheet range. For example, `=SUM(B2:B4)` in B5 groups rows 2 through 4 when summaries follow the detail. It supports nested row and column groups inside the specified rectangle. Nonadjacent totals, multiple formula references, and cross-sheet summaries need explicit grouping. [Excel Auto Outline](https://learn.microsoft.com/en-us/office/vba/api/excel.range.autooutline)

`AddWorksheetSubtotals(range, new[] { 0, 1 }, new[] { 2 }, ExcelSubtotalFunction.Sum)` groups an ordered range by its first two fields and totals the third. It inserts whole rows, updates supported workbook references, and writes a grand total. Blank keys contribute to their enclosing totals. You can place summaries above or below the detail, add manual page breaks, and use the 101–111 subtotal codes to omit manually hidden rows. Existing row outlines, tables and filtered source data need separate editing before insertion. Excel skips filtered rows for both formula variants. [Excel Subtotal command](https://learn.microsoft.com/en-us/office/vba/api/excel.range.subtotal)

#### Configure editing permissions

```csharp
result.SetWorksheetEditableRange("Summary", "Inputs", new[]
{
    new ExcelRange("Summary", "B2:B20")
});
result.SetWorksheetAllowedActions("Summary",
    ExcelWorksheetAllowedActions.SelectUnlockedCells | ExcelWorksheetAllowedActions.AutoFilter);
result.SetWorkbookProtection(structureLocked: true);
```

Set editable ranges before protecting the sheet. Use `GetWorksheetEditableRanges`, `GetWorksheetAllowedActions`, and `GetWorkbookProtection` to read the saved configuration. Cell styles retain their locked and unlocked flags. Excel enforces the spreadsheet permissions. Use Excel for protection changes that require an existing password or identity. File encryption is configured separately. [Excel worksheet protection](https://support.microsoft.com/en-us/excel/protect-a-worksheet)

To make a single input cell editable on a protected sheet, use `SetCellLocked` before protecting the sheet. Use `SetRowHidden` and `SetColumnHidden` to change the visibility of individual dimensions by zero-based index. These methods preserve existing sizes and outline levels. On protected sheets, the corresponding row or column formatting permission must be enabled.

```csharp
result.SetCellLocked(new ExcelCell("Summary", "B2", ExcelCell.ValueTypes.All), locked: false);
result.SetRowHidden("Summary", rowIndex: 9, hidden: true);
result.SetColumnHidden("Summary", columnIndex: 2, hidden: false);
```

#### Read the unsaved-changes state

`ExcelDataOperationsBase.HasUnsavedChanges` returns a nullable Boolean. Open XML returns `false` for a clean open workbook, `true` for pending workbook edits, and `null` when there is no open workbook. A successful `Save` or `SaveAs` clears the state. Saving a copy leaves the current workbook's state intact. Call `Save` to update the current workbook and clear its unsaved-changes state. Engines without change tracking return `null`.

```csharp
bool? pendingChanges = workbook.HasUnsavedChanges;
if (pendingChanges == true)
{
    workbook.Save();
}
```

### Edit rules and tables and exchange data

Use `SetDataValidation` for the validation metadata of a rectangle. Excel applies the validation when users edit that range. Pass null to remove a classic rule whose range matches exactly. `GetDataValidations` reports classic rules, including multiple stored ranges.

```csharp
var cells = new ExcelRange("Summary", "B2:B20");
result.SetDataValidation(cells, new ExcelDataValidationRule
{
    Type = ExcelValidationType.Whole,
    Comparison = ExcelRuleOperator.Between,
    Formula1 = "1",
    Formula2 = "20",
});
result.SetConditionalFormattingRule(cells, new ExcelConditionalRule
{
    Type = "cellIs",
    Comparison = ExcelRuleOperator.GreaterThan,
    Formula1 = "10",
    Formatting = new ExcelCellFormatting { FillColor = Color.Gold }
});
var displayStyle = result.GetDisplayedCellFormatting(
    new ExcelCell("Summary", "B2", ExcelCell.ValueTypes.All));
```

The displayed style follows classic rule priority and Stop If True. Literal comparisons can use stored cell values. Pass `calculateRules: true` for expression rules and calculated operands. For HTML, set `RenderConditionalFormatting = true` and use `FormulaCalculationMode.CalculateIfMissing` to permit rule formula evaluation. Classic color scales, data bars and icon sets can also be edited. HTML uses a background color for a color scale, a visible bar for a data bar and a symbol for an icon set. Formula thresholds require rule calculation. Unsupported classic rule types fail explicitly when encountered in the display path. Extended rules are retained in the workbook. Extended data bar styling is outside these APIs.

```csharp
result.WriteRangeValues(new ExcelCell("Summary", "A1", ExcelCell.ValueTypes.All),
    new object[,] { { "Region", "Sales" }, { "East", 12 }, { "West", 8 } });
var table = new ExcelRange("Summary", "A1:B3");
result.SortRangeValues(table, new[] { new ExcelSortKey(1, descending: true) });
result.AddExcelTable(table, "QuarterlySales");
result.SetExcelTableValueFilters("Summary", "QuarterlySales",
    new[] { new ExcelValueFilter(0, new[] { "East" }) });
result.SetDefinedName(new ExcelDefinedName("QuarterAmounts", "Summary!$B$2:$B$3"));
using var output = new MemoryStream();
result.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset);
```

Matrix writes validate the rectangle and the supplied values before changing the workbook. Use `ReadRangeValues(cells, FormulaCalculationMode.UseCachedValueOnly)` to read a rectangular, zero-based matrix. Formula-free sort ranges can retain explicit cell styles and keep tied rows in their original order. Resolve merged cells, annotations and active filters before sorting a decorated range. Value filters match displayed values, and the engine reapplies row visibility when you set them. A table must have unique text headers. `RenameExcelTable("Summary", "QuarterlySales", "PostedSales")` updates structured references such as `=SUM(QuarterlySales[Amount])`, supported workbook formulas and defined names, and a PivotTable cache that uses the table as a local source. The operation retains table filters, calculated-column metadata, explicit formatting, and saved results. Text passed to `INDIRECT`, formulas in a separate workbook, and provider-managed or XML-mapped tables require separate handling. [Excel structured references](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables)

`RemoveExcelTable("Summary", "PostedSales")` converts the table to a range and retains its cell contents and explicit formatting. For example, `=SUM(PostedSales[Amount])` becomes `=SUM(Summary!$B$2:$B$21)`. A formula such as `=[@Amount]*2` becomes a reference with a relative row. The conversion removes automatic table styling and releases filter-hidden rows while retaining supported outline and manual visibility. A local PivotTable source becomes a fixed range that includes the original headers and excludes totals. Unsupported selectors and contextual rules that cross the table boundary raise an exception before the change is applied. [Convert an Excel table to a range](https://support.microsoft.com/en-us/excel/convert-an-excel-table-to-a-range-of-data)

`SetExcelTableHeadersVisible("Summary", "PostedSales", false)` hides the table header and keeps data at the same coordinates. The table retains its column names for formulas and PivotTable refresh. Hiding clears the header cells and existing table filter. Showing restores the names and empty filter buttons in the row immediately above the data. Free that row before showing the header if it already contains data. [Excel table formatting options](https://support.microsoft.com/en-us/excel/format-an-excel-table)

`SetExcelTableTotalsRow("Summary", "PostedSales", true, totals)` inserts a totals row and shifts cells below the table within its columns. For example, `ExcelTableTotal.ForLabel(0, "Total")` labels the first column and `new ExcelTableTotal(1, ExcelTableTotalFunction.Sum)` creates a filter-aware subtotal in the second column. `ExcelTableTotal.ForFormula` supplies a custom calculation. Hiding the row reverses the cell shift, and `GetExcelTableTotals` reads the settings retained for later use. The table retains its data bounds, filters and sort. The ordinary structural-edit restrictions still apply. A shift through a fixed PivotTable source or report requires Excel. [Excel table totals](https://support.microsoft.com/en-us/excel/get-started/total-the-data-in-an-excel-table)

Use `AddExcelTableRows`, `RemoveExcelTableRows`, `AddExcelTableColumns`, and `RemoveExcelTableColumns` for relative zero-based edits within a table. For example, use `GetExcelTables` to read `DataRowCount` and pass that position to `AddExcelTableRows` to append. These operations shift cells in the affected table columns or rows and update supported references. A table with an active filter permits appending rows and editing columns. Clear the criteria before inserting within or deleting data rows. Removing a filtered column reapplies the remaining criteria, preserves collapsed outlines, and remaps the remaining sort fields. Removing all records retains an empty insertion row. Adding records fills supported calculated columns.

`RemoveExcelTableDuplicates("Summary", "PostedSales", new[] { 0, 2 })` retains the first record for each pair of displayed values in columns one and three. The comparison includes rows hidden by filters. The operation retains or updates ordinary formulas, totals, and supported filters. It compacts cells inside the table and keeps other cells at their coordinates. Array and spill formulas, partially covered shared formulas, merged cells, and unsupported annotations or rules are rejected. Formula filters can require the calculation engine to compute moved results. [Excel duplicate values](https://support.microsoft.com/en-us/excel/filter-for-or-remove-duplicate-values)

`ResizeExcelTable` can change its data row count while retaining its header and columns. Tables with totals, calculated columns or an active filter require additional handling. `SaveCopyTo` writes the current package type and encryption configuration and leaves the caller's stream open. [Excel table overview](https://support.microsoft.com/en-us/excel/overview-of-excel-tables)

Use `ReapplyWorksheetValueFilters` or `ReapplyExcelTableValueFilters` after changing filter inputs. Reapply combines the current filter and the collapsed outline state for each data row. An individual manual hide in those rows can be overwritten because the XLSX stores a single hidden flag.

Use `SetWorksheetDynamicFilters` or `SetExcelTableDynamicFilters` for relative calendar periods, a month or quarter across all years, and values above or below the numeric average. The average uses all numeric entries in the filter column. Relative periods use the local date or the optional reference date at creation. Reapply evaluates relative periods against the then-current local date. Weeks begin on Sunday and other periods use the calendar year. Use an Excel date format or write a `DateTime` value to include a date in a calendar filter.

Use `SetWorksheetDateGroupFilters` or `SetExcelTableDateGroupFilters` to select fixed calendar groups from a filter dropdown. For example, include any entry in December 2026 or on January 3, 2027, together with blank cells and a value-list filter in the adjacent column.

```csharp
result.SetWorksheetDateGroupFilters(new ExcelRange("Summary", "A1:B100"),
    new[] { new ExcelDateGroupFilter(0, new[] {
        new ExcelDateFilterSelection(new DateTime(2026, 12, 1), ExcelDateFilterPrecision.Month),
        new ExcelDateFilterSelection(new DateTime(2027, 1, 3), ExcelDateFilterPrecision.Day)
    }, includeBlanks: true) },
    new[] { new ExcelValueFilter(1, new[] { "East" }) });
```

Groups within a field are alternatives. Filters on different fields must all match. Year through second precision is supported with Gregorian date formats and both Excel date systems. Imported non-Gregorian selections and Excel's fictitious February 29, 1900 at day or time precision require Excel. Use a separate value filter field to combine date groups with text statuses. [Open XML date groups](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.dategroupitem)

`ApplyWorksheetAdvancedFilter(new ExcelRange("Summary", "A1:C100"), new ExcelRange("Summary", "F1:H3"))` applies a worksheet criteria range. For example, put `Region`, `Amount`, and `Amount` across the criteria headers. The row `East`, `>=5`, `<=15` selects eastern entries in a numeric interval. A second criteria row adds an alternative. Enter `=East` as a text value for an exact match, or use a formula such as `="=East"` in the criteria cell. For comparison with a calendar date, format a criteria cell as a date and enter the date value.

Use a separate criteria header for formulas that evaluate the source row. For example, on the same worksheet use `=C2>AVERAGE($C$2:$C$100)` below a header such as `Above average` in the criteria range. Formula criteria require the Open XML calculation engine and use its supported formulas. `FindAdvancedFilterRows` returns the matching row numbers. `CopyAdvancedFilterRows` copies cached values and can project selected columns. The in-place filter writes the native list and criteria range names. Pass the uniqueness setting again when reapplying. Applying or clearing a filter recalculates hidden rows in the source range and retains collapsed outlines. [Excel advanced criteria](https://support.microsoft.com/en-us/excel/filter-by-using-advanced-criteria)

Use `SetWorksheetVisualFilters` or `SetExcelTableVisualFilters` with `ExcelVisualFilter.CellColor`, `FontColor`, `Icon`, or `NoIcon`. For example, `ExcelVisualFilter.Icon(2, "3TrafficLights1", 2)` matches the highest traffic-light icon in the third filter column. Appearance matching uses stored cell formatting and the classic conditional rules that the engine can evaluate. It includes formatted text runs for font filters. The color of table banding and extended icon sets require Excel. Reapply the filter after changing styles or the values that drive conditional formatting. [Excel filter operators](https://learn.microsoft.com/en-us/office/vba/api/excel.xlautofilteroperator)

Worksheet and table comparison filters support one or two conditions per field. For example, combine `GreaterThanOrEqual` 5 with `LessThanOrEqual` 15 to select an inclusive range. Use `DateTime` operands for Excel dates and `*` or `?` in text equality or inequality conditions. The engine saves date operands as numbers in the workbook's date system. Reading the criteria returns their stored text.

```csharp
result.SetExcelTableTopFilters("Summary", "QuarterlySales",
    new[] { new ExcelTopFilter(2, 20, percent: true) },
    new[] { new ExcelComparisonFilter(0, ExcelRuleOperator.Equal, "East*") });
```

The example shows the top 20 percent of numeric entries in the third column that also match the region criterion in the first column. Ranking uses the full column within the filter range, even when other criteria hide some rows. The percentage counts whole entries, with a minimum of one when there are numeric entries. Ties at the cutoff are included. Call the existing reapply methods to update visibility and the ranking cutoff after editing the data. [Excel AutoFilter](https://support.microsoft.com/en-us/excel/get-started/filter-data-in-a-range-or-table-in-excel)

#### Sort worksheet ranges and Excel tables

```csharp
result.SortExcelTable("Summary", "QuarterlySales", new[]
{
    new ExcelSortKey("Region"),
    new ExcelSortKey("Sales", descending: true)
});
result.SortRange(new ExcelRange("Summary", "E2:I3"),
    new[] { new ExcelSortKey(0) }, leftToRight: true);
```

`SortRange` and `SortExcelTable` save the last sort definition and keep the order of tied records. Hidden rows stay at their coordinates in a row sort. Hidden columns stay at their coordinates in a left-to-right sort. Table sorting excludes the header and totals. Both sorts support value lists, comparison, ranking, dynamic and supported appearance filters. Empty keys sort last in both directions. Errors sort together and retain their input order. Dates sort as numbers and numbers stored as text sort as text. Use the same filter and sort range for worksheet sorting.

Use positional keys for ranges and names or positional keys for tables. In a left-to-right range sort, each key is a zero-based row offset and `hasHeader` controls whether the first column stays in place. Pass `matchCase: true` to distinguish letter case. The legacy `SortRangeValues` keeps its value-only contract.

Use the culture overload to choose text comparison for the current sort. Excel stores the case-sensitive setting and each sort key. Excel uses its own collation settings when it reapplies the saved sort. `WithCustomOrder(new[] { "High", "Normal", "Low" })` sorts the named entries first, then orders remaining values normally. The custom list is saved in the sort condition.

`WithCellColor`, `WithFontColor`, and `WithIcon` move the chosen color or classic conditional icon to the front of an ascending sort. A descending visual key moves the chosen appearance to the end. Use multiple visual keys to rank multiple colors. A conditional rule must cover the whole moving axis within any affected field. The engine evaluates the supported classic rules before rearranging cells and saves the color or icon criterion for use in Excel.

For formula cells used as value keys, provide a saved result first. Relative references in moved formulas are translated and those cells' cached results are cleared. References in formulas elsewhere keep their original coordinates. A shared-formula group can be sorted if all of its cells are included and visible. Its members become ordinary formulas that can be translated individually. Use explicit recalculation to refresh dependent results. The engine rejects unsupported cases before changing worksheet cells. These include partial shared groups, array and data-table formulas, unsupported filter criteria, merges, cell annotations, intersecting data validation, extended workbook rules, and existing PivotTable output. [Excel sorting options](https://support.microsoft.com/en-us/excel/sort-data-in-a-range-or-table-in-excel)

#### Multi-area validation and conditional formatting

`SetDataValidationForAreas` writes one rule for an ordered set of nonoverlapping ranges on a worksheet. With `useExtendedStorage: true`, a list rule can use a direct reference such as `'Lookup'!$A$2:$A$20`. Read it back with `GetExtendedDataValidations`. Changing a rule on the same set of areas keeps its storage format. Remove the old rule first to switch formats. Excel applies the validation when the file opens. [Extended data-validation specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6)

Use `SetConditionalFormattingRuleForAreas` for one rule across separate ranges. Relative formulas use the upper-left cell of the first supplied range. `MoveConditionalFormattingRule` changes the evaluation order of classic and independent extended rules. `SetConditionalDataBarAppearance` adds solid or gradient fills and axis placement to an existing data bar. The classic definition remains available for Open XML export and rendering. Excel renders the modern data bar and its axis. [Excel conditional-format rule specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/025ea6e4-ad42-43ea-a016-16f4e4688ac8)

#### Select special cells

`FindSpecialCells(new ExcelRange("Summary", "B2:H100"), ExcelSpecialCellKind.Blanks)` returns matching, nonoverlapping rectangles. Use `Visible` to exclude hidden rows and columns, `Notes` for legacy worksheet notes, or `LastUsedCell` to inspect the full worksheet. Other selections stay within the supplied rectangle, including a one-cell range. The first cell supplies the reference rule for the same-validation and same-conditional-formatting selections. A cell can qualify by sharing one conditional formatting rule with that reference cell.

`Constants` and `Formulas` accept flags for numbers, text, logical values, or errors. Specific formula result types require cached results or `CalculateIfMissing`. A fixed array's cells count as formulas. A dynamic spill's anchor counts as a formula and its output cells count as occupied cells. An empty string returned by a formula is text. [Excel XlCellType](https://learn.microsoft.com/en-us/office/vba/api/excel.xlcelltype)

#### Find, replace, and paste values

`FindRangeCells` searches displayed values or stored formulas and supports Excel wildcards, whole-cell matches, and case-sensitive searches. `ReplaceRangeText` replaces matches in text constants and retains cell styles. A match in a rich-text cell or a grouped formula output is rejected before edits begin. Use `PasteRangeValues` with `transpose: true` to exchange rows and columns. It reads a complete snapshot before writing, so overlapping ranges are supported. Formula cells contribute results in the selected calculation mode, and error values retain their cell type.

`ReplaceRangeFormulaText` edits ordinary cell formulas including their leading equals sign. It validates each changed expression before writing. Use `FindRangeCells(..., searchFormulas: true)` to check the selected formulas beforehand, including expanded shared-formula references. Use the individual array and shared-formula editing operations where applicable.

`PasteRangeSpecial` supports values, formulas, their number-format variants, and stored cell styles. It accepts both transpose and skip-blanks options. A transpose rotates relative A1 references and keeps a single mixed or absolute reference fixed. For example, transposing `=$A2+A$1+A2` from B2 to E3 produces `=$A2+A$1+E2`. Full-column, full-row and mixed-reference ranges require separate formula editing. The paste modes operate inside one workbook and leave comments, validation rules, column widths and conditional formatting metadata in place. [Excel PasteSpecial API](https://learn.microsoft.com/en-us/office/vba/api/excel.range.pastespecial)

`FillRangeDown` and `FillRangeRight` copy the first row or column, including ordinary formulas and their explicit cell styles. Relative references follow each destination. Fill one row or column with a linear, growth, calendar or custom-list series using `FillRangeSeries`, `FillRangeGrowthSeries`, `FillRangeDateSeries` or `FillRangeCustomList`. A monthly series starting January 31 uses February's last day and returns to day 31 in March. Use Excel's Flash Fill for inferred patterns from examples. For a known transformation such as joining first and last names, write an explicit formula, then fill it down. [Excel Flash Fill](https://support.microsoft.com/en-us/excel/using-flash-fill-in-excel)

`RemoveRangeDuplicates` compares the displayed values for the selected key columns and compacts a rectangular range of values. `SplitRangeText` understands quoted fields and stores text including leading zeroes. With `SplitRangeFixedWidthText`, supply character positions like `new[] { 0, 3, 12 }` to split fixed fields. Both modes return text. Use worksheet formulas or application code to convert individual fields to locale-specific numbers and dates. These operations validate the affected ranges before editing. [Excel duplicate values](https://support.microsoft.com/en-us/excel/get-started/filter-for-unique-values-or-remove-duplicate-values)

`ConsolidateRangesByPosition` aggregates matching positions across equal-size source rectangles. Pass `linkToSources: true` to write ordinary formulas that update with their source cells. Otherwise the engine writes evaluated values. Align source rows and columns before consolidation. Category-based consolidation and linked reports with Excel's expandable source rows remain Excel operations. [Excel consolidation](https://support.microsoft.com/en-us/excel/consolidate-data-in-multiple-worksheets)

### Edit threaded comments

Register or reuse workbook people with `SetThreadedCommentPerson` and `GetThreadedCommentPeople`. A local author uses a workbook GUID and a display name. Use `AddCellThreadedComment` to start a conversation, or pass its identifier as `parentId` to reply. Store mentions using a workbook person identifier and a span of comment text. `SetCellThreadedCommentResolved` resolves or reopens the thread. Older Excel versions can read a compatible note placeholder. The note API excludes these placeholders.

Open XML stores supplied identities and mention spans in the file. Provider lookup, participant authentication, live collaboration, and mention notifications require Excel or a connected service. [Excel threaded-comment format](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e0fb917a-1107-409a-852f-13b47aea70dc) · [Excel comment authoring](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-comments)

### Edit pictures, charts, hyperlinks, and notes

```csharp
var logo = result.AddWorksheetPicture(new ExcelRange("Summary", "D2:F4"),
    File.ReadAllBytes("logo.png"), "image/png", "Logo", "Company name");
result.MoveWorksheetPicture(logo, new ExcelRange("Summary", "E2:G4"));
var chart = result.GetWorksheetChartObjects("Summary").First();
result.SetWorksheetChartTitle("Summary", chart.Id, "Sales by region");
result.SetWorksheetChartSeriesRanges("Summary", chart.Id, 0,
    new ExcelRange("Summary", "B2:B3"), new ExcelRange("Summary", "A2:A3"));
var noteCell = new ExcelCell("Summary", "A1", ExcelCell.ValueTypes.All);
result.SetCellNote(noteCell, new ExcelCellNote("Report heading", "Analyst"));
result.SetCellHyperlink(noteCell, new ExcelCellHyperlink
{
    Target = new Uri("https://example.org/reports"),
    ScreenTip = "Open reports"
});
```

Use `AddWorksheetChart` to create a classic column, bar, line, area, pie, or doughnut chart. Supply each series as a one-dimensional values range and, optionally, a matching category range and a legend name. Use `SetWorksheetChartSeries` to replace all linked series on an existing chart of one of these types. Use `RemoveWorksheetChart` to remove a top-level classic chart. A linked PivotChart uses the PivotTable APIs below.

The drawing editing API uses top-level objects and stable drawing identifiers within a sheet. New pictures accept PNG, JPEG and GIF bytes. A move sets the object's two-cell anchor from the requested rectangle. Chart title and series edits target classic charts. Use a single row or column for series ranges. Worksheet notes use legacy Excel notes. Threaded comments are retained as a separate stored feature.

## Open and save workbooks using streams

Pass a readable stream positioned at the first package byte to the stream constructor. The engine copies the remaining bytes into an internal snapshot, including when the stream cannot seek. The caller owns the input stream and can close it after the constructor returns. File encryption options, formula evaluation culture, and package load limits apply as they do for a path-based open.

```csharp
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

using Stream input = File.OpenRead("template.xlsx");
using var workbook = new OpenXmlExcelDataOperations(input,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
workbook.WriteCellValue("Inputs", 0, 0, "Example");

using var output = new MemoryStream();
workbook.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset);
output.Position = 0;
using var reopened = new OpenXmlExcelDataOperations(output,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
```

`SaveCopyTo` leaves the output stream open at the end of the bytes it wrote. Rewind a seekable output stream before reopening it. For a streamed workbook attached to a formula session, set `FormulaWorkbookName` in the options to give it a session identity.

## Create and refresh classic PivotTables

Use `GetPivotTables(sheetName)` to read the report range, source type and stored field names. Existing reports, including reports with external or data-model sources, can be inspected through this API.

```csharp
var report = new ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All);
var layout = new ExcelPivotTableLayout("Region", "Sales")
{
    ColumnField = "Year",
    ValueCaption = "Total Sales",
    Aggregation = ExcelPivotAggregation.Sum
};
workbook.AddPivotTable("SalesPivot", new ExcelRange("Data", "A1:C50"),
    report, layout, FormulaCalculationMode.UseCachedValueOnly);

// After changing the data, rebuild the cache and displayed values.
workbook.RefreshPivotTable("Summary", "SalesPivot",
    FormulaCalculationMode.CalculateIfMissing);
```

Open XML writes an Excel-editable PivotTable, its source cache, and its displayed cells. Excel can open and refresh the created report. Use `AddPivotTableFromExcelTable` to follow the size of an Excel table after adding rows. The range overload keeps the same source boundaries. The source must have unique, nonempty text headers. Both APIs take an explicit formula-result policy for source cells. The engine rejects a source rectangle before changing the report when even empty cache records would exceed the configured XML part limits.

Use `GetPivotTableLayout` to read a supported report configuration before editing it. `SetPivotTableLayout` changes the fields and aggregations. `SetPivotTableSourceRange` replaces its worksheet source. `RemovePivotTable` clears the report while keeping the source data. Existing cells outside the old report block growth into their locations.

```csharp
var report = new ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All);
var layout = new ExcelPivotTableLayout(
    new[] { "Company", "Cost center" },
    new[]
    {
        new ExcelPivotValueField("Actual", caption: "Total Actual"),
        new ExcelPivotValueField("Plan", caption: "Total Plan"),
        new ExcelPivotValueField("Actual", caption: "Share of Actual")
            { Display = ExcelPivotValueDisplay.PercentOfGrandTotal }
    })
{
    ColumnFields = new[] { "Year", "Quarter" },
    DateGroups = new[]
    {
        new ExcelPivotDateGroup("Booked", "Year", ExcelPivotDatePeriod.Year),
        new ExcelPivotDateGroup("Booked", "Quarter", ExcelPivotDatePeriod.Quarter)
    },
    ReportFilters = new[] { new ExcelPivotReportFilter("Status", new object[] { "Approved" }) },
    ValueFilters = new[] { new ExcelPivotValueFilter("Company", "Total Actual", 10) }
};
workbook.AddPivotTable("ControlPivot", new ExcelRange("Data", "A1:F500"),
    report, layout, FormulaCalculationMode.UseCachedValueOnly);
```

Classic reports support nested row and column fields, value columns, compact, outline or tabular rows, optional subtotals and grand totals, report and axis item selections, descending label order, and value filters on aggregated groups. Filter by top or bottom group count, cumulative percentage or sum, by numeric comparison, or by an inclusive interval and its complement. Date grouping supports years, quarters, months, days, hours, minutes, and seconds. Multi-day intervals, such as seven-day buckets, are anchored at the starting date. Values can show a percentage of the grand, row or column total, or a running total or previous-item difference along a single-field base axis.

To display only companies whose total actuals are from 100 through 1,000, set `layout.ValueFilters` to `new[] { new ExcelPivotValueFilter("Company", "Total Actual", ExcelRuleOperator.Between, 100, 1000) }` before you create or update the report. The comparison uses the total for each company after item selections are applied. On a nested row or column field, Open XML applies the filter within each parent group. Use `ExcelRuleOperator.NotBetween` to keep companies with totals below 100 or above 1,000.

To rank companies until their values reach 60 percent of the total, use `new ExcelPivotValueFilter("Company", "Total Actual", ExcelPivotRanking.Percent, 60)`. Use `ExcelPivotRanking.Sum` for a fixed cumulative target, or set `takeLowest: true` to start at the lowest value. For example, with group totals of 4, 7, 12 and 20, the top 50 percent keeps 20 and 12 because 20 alone is below half of 43. If a percent or sum limit cuts through equal values, Open XML uses the source order to choose among the tied groups. Excel may display a different member of the tie.

Use `ItemGroups` to group specific source values in a named field. This layout combines East and North as Coastal. It displays the original regions under each territory and leaves other regions as individual items.

```csharp
var layout = new ExcelPivotTableLayout(
    new[] { "Territory", "Region" },
    new[] { new ExcelPivotValueField("Sales") })
{
    ItemGroups = new[]
    {
        new ExcelPivotItemGroup("Region", "Territory", "Coastal", new object[] { "East", "North" })
    }
};
```

You can define more than one group within a derived field with disjoint member lists. To add a level above Territory, put Market before Territory on the report axis and add `new ExcelPivotItemGroup("Territory", "Market", "Domestic", new object[] { "Coastal", "South" })` to `ItemGroups`. The higher level refers to the labels in the field immediately below it. Each field can have one parent. Use `DateGroups` for calendar groups on another field. The cache keeps the named group membership when a member temporarily disappears from the source.

To group a numeric source field in place, use `layout.NumberGroups = new[] { new ExcelPivotNumberGroup("Amount", 5, 0, 20) }`. Use the source field itself on a report axis. The first interval covers values from 0 up to 5, and the last covers values from 15 through 20. The report shows values outside the fixed boundaries in separate groups. Omit either boundary to have the engine derive it from the source values. Fractional intervals use decimal separators from the formula evaluation culture.

Refreshing a shared cache updates all of its reports in one workbook change. The cache and displayed results remain available if a report cannot be rebuilt or expanded safely. You can also ask Excel to refresh a local PivotTable on open with `SetPivotTableRefreshOnOpen`. Use `ExcelPivotDateGroup` to set either boundary. An omitted boundary uses the earliest or latest source timestamp. The five-argument constructor uses dates at midnight. Use the overload with `dayInterval` to preserve a time on either boundary. Every calendar group derived from the same source column must use the same boundaries. For example, define seven-day buckets from January 1 through January 31 as follows.

```csharp
layout.DateGroups = new[]
{
    new ExcelPivotDateGroup("Booked", "Week", ExcelPivotDatePeriod.Day,
        new DateTime(2025, 1, 1), new DateTime(2025, 1, 31, 23, 59, 59), dayInterval: 7)
};
```

Multi-day intervals must be the sole calendar grouping for the source column. A one-day group uses the calendar day and month, so use a separate year field to distinguish the same day in different years. Hours, minutes, and seconds group the corresponding part of each timestamp. [Excel grouping periods](https://learn.microsoft.com/en-us/office/vba/api/excel.range.group)

A PivotTable with a source in another saved workbook can be refreshed when both workbooks are open and attached to the same `OpenXmlWorkbookSession`. The external source reference is retained when you save the refreshed workbook.

```csharp
using var session = new OpenXmlWorkbookSession();
session.Attach(sourceWorkbook);
session.Attach(reportWorkbook);
reportWorkbook.RefreshPivotTable("Summary", "ControlPivot",
    FormulaCalculationMode.UseCachedValueOnly);
```

Open XML uses the attached workbook's current data. For a classic report backed by a flat database or text connection, the application can retrieve the rows and call `RefreshExternalPivotTable`. The update rebuilds the cache and all reports that use it, keeping the Excel connection in the workbook. Use `GetPivotTables` to identify the connection by its stored ID and name. The ID matches the connection returned by `GetWorkbookExternalData`.

```csharp
workbook.RefreshExternalPivotTable("Summary", "SalesPivot", new object[,]
{
    { "Region", "Sales" },
    { "East", 12m },
    { "West", 7m }
});
```

Supply the connection's original headers in source order. The application executes its own data query and supplies at least one result row. The original workbook connection remains available for a later Excel refresh.

See [OLAP and embedded Data Model limits](#olap-and-embedded-data-model-limits) for model-backed reports.

Use `CopySheets` or `MoveSheets` with both the report sheet and its source worksheet when transferring a range-based report to another workbook. For example, transfer `Summary` and `Data` together if the report uses `Data!A1:F500`. Transferred reports retain their shared caches and use the destination names assigned to the source sheets. A source worksheet that is still needed by a report in the original workbook cannot be moved on its own.

A calculated field uses source-field sums for each displayed group, subtotal or grand total. Its arithmetic expression can also refer to an earlier calculated field in the layout. For example, the following layout shows a variance and a variance rate by company.

```csharp
var layout = new ExcelPivotTableLayout(new[] { "Company" }, new[] {
    new ExcelPivotValueField("Variance", caption: "Actual vs Plan"),
    new ExcelPivotValueField("VarianceRate", caption: "Relative Variance")
})
{
    CalculatedFields = new[] {
        new ExcelPivotCalculatedField("Variance", "=Actual-Plan"),
        new ExcelPivotCalculatedField("VarianceRate", "=Variance/Plan")
    },
    DateFilters = new[] { new ExcelPivotDateFilter("Booked",
        new DateTime(2026, 1, 1), new DateTime(2026, 12, 31)) }
};
```

A calculated item adds a member to a report axis. For example, use the following layout to calculate a sales ratio between two companies. With a year on the column axis, the total of the calculated item is the sum of the ratios for each year, as in Excel.

```csharp
var layout = new ExcelPivotTableLayout("Company", "Sales")
{
    ColumnField = "Year",
    CalculatedItems = new[] {
        new ExcelPivotCalculatedItem("Company", "West / East", "=Company[West]/Company[East]")
    }
};
```

Calculated items support arithmetic on stored text items and earlier calculated items in one field. That field may be on an inner or outer level of either axis. The engine includes empty source combinations when evaluating the calculated item and sums its leaf results into the displayed subtotals and totals. Normal Sum values are required. Calculated fields and calculated items can share a report. A calculated item changes the source aggregates before the calculated field evaluates them. For example, with `=Company[West]-Company[East]` as an item and `=Sales^2` as a field, Excel squares the adjusted sum for the item and for each total. Reports can share a cache with calculated items when they use the calculated item's source field on an axis. Manual item selections on that field, calendar grouping and ranking filters combined with calculated items require Excel.

Use `AddPivotSlicer` for an existing ungrouped row, column or report-filter field. Use `AddPivotTimeline` for a date column stored as dates in the PivotTable cache. A calendar group's base date field qualifies, as does a date-only source column that sits outside the report axes and value fields. A new control can be placed on a dashboard and starts with the report's current filter. `GetPivotControls()` lists control cache names and their connected reports. [Microsoft slicer view specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/69c0e0f9-d014-4bd5-9f2d-2f554c715083) · [Microsoft timeline state specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aa9bf132-1afa-4ce9-b3d2-e6dc00e48fde)

```csharp
workbook.AddPivotSlicer("Summary", "ControlPivot", "Company",
    new ExcelRange("Dashboard", "B2:E14"), "Slicer_Company", caption: "Company");
workbook.SetPivotSlicerSelection("Slicer_Company", new object[] { "East", "West" },
    FormulaCalculationMode.UseCachedValueOnly);
workbook.AddPivotTimeline("Summary", "ControlPivot", "Booked",
    new ExcelRange("Dashboard", "G2:M10"), "Timeline_Booked");
workbook.SetPivotTimelineSelection("Timeline_Booked", new DateTime(2026, 1, 1),
    new DateTime(2026, 3, 31), FormulaCalculationMode.UseCachedValueOnly);
workbook.ClearPivotTimelineSelection("Timeline_Booked", FormulaCalculationMode.UseCachedValueOnly);
```

Pass an empty selection to clear a slicer filter. Changing a filter updates the connected local reports and their cache together. Excel is required for custom control appearances, for a slicer on a field with a calculated item, or for changing the layout or source of a bound report or removing the report.

An Excel-compatible copy includes the connections between the transferred control views and the transferred reports. You can copy a report by itself, or copy a dashboard without any report and retain its standalone control and source cache. Moving a report by itself detaches it from the controls on the original dashboard. If the report and its data source both move while its views stay behind, use a saved destination so the original dashboard can retain a link to the moved source. Moving the dashboard by itself leaves its reports in the original workbook. If a control name is already in use at the destination, the engine adds a numeric suffix to the copied cache or view name.

```csharp
source.MoveSheets(new[] { "Data", "Summary", "Dashboard" }, destination);
```

Use `AddPivotChart` to create a chart linked to a local classic report. The chart can be placed on a different worksheet from the PivotTable. Open XML creates and refreshes classic column, bar, line, area, pie and doughnut PivotCharts. Pie and doughnut charts use the first visible series. Refreshing a report updates the chart data for the usual SVG, HTML and PDF exports.

```csharp
workbook.AddPivotChart("Summary", "ControlPivot", new ExcelRange("Dashboard", "B2:L18"),
    "Actual and Plan", ExcelPivotChartType.Column, FormulaCalculationMode.UseCachedValueOnly);
```

To keep a PivotChart connected in the destination, include its sheet and PivotTable report in the same Excel-compatible copy or move. Include the source worksheet to keep the data local. Open XML rewrites report names and chart ranges when the destination assigns new names.

If you copy the PivotTable alone, its original chart remains linked to the original report. If you move the report alone, the chart left behind becomes an ordinary chart with its cached data. A chart copied or moved on its own likewise becomes an ordinary chart in the destination. This conversion uses the cached chart series. As in Excel, a detached chart combines nested category labels into a single label such as `East A`. For charts with missing caches, transfer the chart with its report. Include all related slicer and timeline views in the same operation.

`AddPivotTimeline` creates a native timeline using a date field or the original date field of a calendar group. The first view shows months. `SetPivotTimelineSelection` updates the report and saved control selection. Imported numeric source cells need Excel date formatting. Classic bar, column and area PivotCharts support stacked and 100% stacked layouts. [Excel timeline state](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ffb2144-d867-4acf-ac8e-142cebc4d238)

Classic PivotTables can combine calculated fields and calculated items in supported layouts. For the scope of model calculations, see [OLAP and embedded Data Model limits](#olap-and-embedded-data-model-limits).

HTML and PDF apply the standard `PivotStyleLight16` using the workbook theme and apply custom differential styles for common PivotTable roles. Additional built-in PivotTable style presets and interactive field buttons in the exported document require Excel.

Transfer the source sheet in the same operation to keep the report's data local. For a report backed by a named Excel table, the source table is copied with the sheet. The cache and supported structured references use its destination name. If the source stays in a saved workbook, the report retains a worksheet link and its stored values. Workbook links require Excel-compatible transfer. When a source sheet moves into a saved workbook and its report stays behind, the engine changes that report to refer to the new workbook.

Open XML remaps custom PivotTable field number formats during transfer and retains custom value formats during refresh. Worksheets with connection-backed tables, custom table styles, or additional table relationships require Excel for transfer. [Working with PivotTables in the Open XML SDK](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-pivottables) · [Refreshing PivotTables in Excel](https://support.microsoft.com/en-us/excel/refresh-pivottable-data) · [Calculate values in a PivotTable](https://support.microsoft.com/en-us/office/calculate-values-in-a-pivottable-11f41417-da80-435c-a5c6-b0185e59da77)

## OLAP and embedded Data Model limits

Refreshing OLAP PivotTables and recalculating embedded Excel Data Models are outside the scope of the Open XML engine. This includes evaluating cube measures, applying model relationships, and recalculating DAX measures. Use Excel or the appropriate analysis runtime to obtain fresh results.

You can inspect saved PivotTable and connection metadata with `GetPivotTables` and `GetWorkbookExternalData`. Supported saves preserve the embedded model and its connections. For example, an application can edit an unrelated sheet and save a copy for later refresh in Excel. The existing PivotTable values remain a snapshot of the last refresh. `RefreshExternalPivotTable` accepts flat data for a classic PivotTable and throws `NotSupportedException` for OLAP and Data Model PivotTables. [Working with PivotTables in the Open XML SDK](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-pivottables)

## Workbook editing capability matrix

The table describes worksheet and workbook operations in desktop Excel and their headless Open XML equivalents. Each related issue tracks the remaining features in its area.

| Feature | Read or retain | Author or edit, and calculate or render |
| --- | --- | --- |
| Range and table sorting | Reads native values and retains saved sort conditions. | Sorts visible rows or columns by values, custom lists, colors, or classic conditional icons. Supports named table columns and intact shared formula groups. Partial shared groups, array and spill groups, and unsupported decorated ranges require Excel or a simpler range. |
| Row and column outlines | Reads stored levels, summary settings, and collapsed markers. | Groups and ungroups whole dimensions, collapses and expands groups, and shows a selected depth. Supported AutoFilter criteria and outline visibility are applied together. Copy preserves stored groups and remaps supported worksheet filter and sort styles. Creates supported formula-based outlines and nested subtotals with optional manual page breaks. |
| Filters and table lifecycle | Reads value-list, date group, comparison, ranking, dynamic and supported appearance criteria. Retains table parts and unsupported filter metadata through ordinary saves. | Creates, renames, converts and resizes supported tables, toggles table headers and totals, edits table rows and columns, sorts and deduplicates table data, and applies or reapplies value lists, text, number and date comparisons and top/bottom ranking by count or percent, relative date periods and numeric averages, and fill, font color and classic icon filters. Fixed date and time groups support optional blank selection and additional value-list fields. Worksheet advanced criteria ranges support in-place filtering, row lookup and copying values. Extended filters and workbook-specific structural restrictions are tracked in [#95](https://github.com/CompuMasterGmbH/CompuMaster.Excel/issues/95). |
| Range tools | Reads displayed values, formulas and typed cell results. | Selects special cells, replaces text and formulas, supports several Paste Special and Fill modes, splits delimited or fixed-width text, and consolidates by position. Excel supplies Flash Fill and category-based consolidation. |
| Rules and annotations | Reads classic and supported extended validation and formatting rules, hyperlinks, notes, threaded comments and stored identities. | Edits multi-area rules, priorities, supported extended validation and data bars, notes, hyperlinks, and threaded comments. HTML and PDF render supported classic conditional styles. Excel renders the modern data bar and handles identity lookup and notifications. |
| Views, protection and printing | Reads saved workbook windows, named custom views, permission flags, editable ranges and print settings. | Changes the active sheet and zoom per window, sets freeze and split panes, password-free permissions, and ordinary, first-page and even-page print settings. Use Excel for password or identity changes, creating or applying named custom views, and cloud Sheet Views. See the [PDF export guide](pdf-export.md) for renderer limits. |
| Charts and drawings | Lists top-level charts, pictures, shapes, text boxes, and sparklines. Retains drawing parts through ordinary saves. | Creates classic charts, edits axes, legends, labels and series styles, and adds basic DrawingML shapes and sparklines. Excel supplies ChartEx creation, editing for grouped drawings and form controls, and rendering for drawing features outside the headless renderer. |
| Classic PivotTables and controls | Reads supported reports, their layouts, chart links, slicers and timelines. | Authors and refreshes classic PivotTables, creates PivotCharts, slicers and timelines, and transfers supported reports and controls between workbooks. A classic external report can be refreshed from application-supplied rows. Data Model and OLAP require their model or cube runtime. |
| What-If Analysis | Reads stored Data Table inputs, Scenario Manager records and summary references. | Authors and recalculates supported Data Tables, creates and applies scenarios, and finds a single bounded Goal Seek input. Excel supplies generated Scenario Summary reports and the Solver add-in. |
| External data, formats and application services | Inspects saved connections and query tables, identifies Power Query and embedded Data Model parts, and retains them through supported saves. | Changes stored connection refresh settings and evaluates supported workbook links and application-provided functions. Use Excel or the appropriate runtime for provider refresh, model calculation, binary format conversion and live workbook services. |

PDF page breaks and border positions can vary with the installed fonts and printer settings. For example, a worksheet fitted to one page wide can have different row breaks when the Normal font is missing. The renderer tries Arial and then Liberation Sans for missing Helvetica. Use the same fonts on both systems when comparing exports. See the [PDF layout guide](pdf-export.md#layout-and-rendering) for print scaling, narrow columns and localized header styles.

## Charts, shapes and in-cell charts

Use `GetWorksheetChartAxes` to find an axis by its stored identifier. `SetWorksheetChartAxis` sets its title, visibility, number format and fixed scale. For example, set a value axis to 0–50 in increments of 10. Reset the scale with `UseAutomaticScale`. A category axis can show a title and a number format. Numerical scale settings use value and date axes. Use `SetWorksheetChartLegend` for legend position and overlay, `SetWorksheetChartDataLabels` for plot or series labels, and `SetWorksheetChartSeriesStyle` for a series' fill and line. The series operations support single-plot column, bar, line, area, pie, and doughnut charts. Excel edits ChartEx, combination-chart labels and other chart types. [Excel chart labels](https://support.microsoft.com/en-us/office/add-or-remove-data-labels-in-a-chart-884bf2f1-2e29-454e-8b42-f467c9f4eb2d)

`AddWorksheetShape` supports rectangles, rounded rectangles, ellipses and text boxes. Use the shape text and anchor APIs to edit top-level unlinked shapes. Old text runs are replaced by plain text. Ordinary saves preserve existing drawing relationships, including those for nested groups, form controls and embedded objects. Excel supplies group editing, control execution, editing linked text or macros, and layout for shapes outside the headless export renderer. The source chart and drawing guides describe which existing contents can be rendered. [Chart export](chart-export.md) · [PDF export](pdf-export.md)

`AddWorksheetSparklines` creates a group of lines, columns or win/loss plots from local worksheet data. For example, set `source` to B2:M10 and `destination` to N2:N10 for nine row series. Read their saved references with `GetWorksheetSparklines`. Excel renders the in-cell charts and edits advanced date-axis and marker settings. Use `RemoveWorksheetSparklineGroup` before assigning the same cells to a different group. [Excel sparkline group format](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/331c1ecb-e49d-4cd0-843d-3ae189dc8a88)

## What-If Analysis

### Create and recalculate Data Tables

`SetWhatIfDataTable` uses the Excel layout that includes a top row and left column. For a two-input table in `D2:F4`, put the model formula in D2, the row-input trials in E2:F2, and the column-input trials in D3:D4. The table stores results in E3:F4.

```csharp
result.SetWhatIfDataTable(new ExcelRange("Summary", "D2:F4"),
    rowInputCell: new ExcelRange("Summary", "A1").AddressStart,
    columnInputCell: new ExcelRange("Summary", "B1").AddressStart,
    immediatelyCalculate: true);
```

For a single row input, put one or more output formulas in the left column beneath the corner. For a single column input, put them in the top row to the right of the corner. Use `GetWhatIfDataTables` to read the output ranges and associated model cells. `RemoveWhatIfDataTable` clears the group and keeps its headers and styles. To resize a table, remove it before creating the new rectangle.

Omit `immediatelyCalculate` to write the formula without results. Recalculate explicitly before a cached-only read, or open in Excel and recalculate. An automatic calculation after editing respects Excel's Automatic Except Data Tables mode. The fresh evaluator handles supported scalar formulas and rejects nested Data Tables or iterative circular models. [Excel Data Tables](https://support.microsoft.com/en-us/excel/calculate-multiple-results-by-using-a-data-table)

### Work with scenarios and goal values

`SetWorksheetScenario` stores up to 32 changing cells. `GetWorksheetScenarios` reads their saved values and `ApplyWorksheetScenario` writes them to the model. Invariant numbers are converted to worksheet numbers and text stays literal. For example, a stored `20.25` becomes a number and `TRUE` remains text, consistent with sampled Excel Scenario Manager records. Stored number format IDs are available for inspection. Applying a scenario keeps the existing changing cells' styles. Use `GetWorksheetScenarioSummaryRanges` to inspect saved result ranges. A Scenario Summary worksheet is a snapshot. Use Excel to generate a new report when its inputs change. [Excel Scenario Manager](https://support.microsoft.com/en-us/excel/switch-between-various-sets-of-values-by-using-scenarios) · [Scenario input storage](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2682468c-c87f-48c5-a82b-b5f915749eb0)

`TryFindGoalSeekInput` searches a finite interval for one changing-cell value whose formula result is within the requested tolerance. For example, a formula `=A1^2+2` and target 102 yield 10 on the interval [3, 21]. The search uses bisection and leaves the workbook untouched. Apply a successful result with `WriteCellValue` and recalculate. Use a continuous model and an interval bracketing the desired result. Discontinuous, invalid or unbracketed results can return false. [Excel Goal Seek](https://support.microsoft.com/en-au/excel/use-goal-seek-to-find-the-result-you-want-by-adjusting-an-input-value)

Solver models require objective and changing cells plus any bounds, constraints, or integer requirements. Use the Excel Solver add-in to edit or execute those models. A headless optimizer can evaluate a model through ordinary workbook formulas and store the accepted inputs with `WriteRangeValues`. Goal Seek supplies a separate single-variable, bounded search. [Excel Solver](https://support.microsoft.com/en-us/excel/define-and-solve-a-problem-by-using-solver)

## Functions that require other engines or data sources

The [function catalog](../tools/excel-function-catalog.csv) tracks evaluator support. The examples below show how to handle formulas that fall outside the current Open XML evaluator. When a workbook already contains the Excel result, a cached-only read or export can use it. A missing cached result requires a calculation engine or an application-supplied result. Open XML reports an unsupported fresh calculation through `FormulaComplexityNotSupportedException`. The EPPlus 4 formula compiler can return the worksheet error `#NAME?` for an unknown function.

When Open XML needs to calculate one of the four `FORECAST.ETS` functions, `TRANSLATE`, `DETECTLANGUAGE`, `STOCKHISTORY`, `CALL`, or `REGISTER.ID`, the exception names the function and states that it is not yet implemented. A registered .NET implementation can still handle that function. See [the implementation follow-up](https://github.com/CompuMasterGmbH/CompuMaster.Excel/issues/66).

| Formula or feature | Current behavior and application alternatives |
| --- | --- |
| `=TRANSLATE("Hola","es","en")` and `=DETECTLANGUAGE("Hola")` | Fresh calculation without a registered implementation raises `FormulaComplexityNotSupportedException`. Register a scalar .NET function that uses a translation or language detection provider, or calculate in Excel. A different provider can return different translations or language codes. [TRANSLATE](https://support.microsoft.com/en-us/excel/functions/translate-function) · [DETECTLANGUAGE](https://support.microsoft.com/en-us/excel/functions/detectlanguage-function) |
| `=STOCKHISTORY("MSFT",DATE(2025,1,2),DATE(2025,1,10))` | Use Excel to populate the historical series. Excel obtains the data from LSEG, whose direct historical-pricing API requires authenticated access. An application with authorized market data can write dates and prices into worksheet cells. A registered scalar function can return one value, while this Excel formula produces a spill range. [STOCKHISTORY](https://support.microsoft.com/en-gb/excel/functions/stockhistory-function) · [Excel's data provider](https://support.microsoft.com/en-us/excel/about-the-stocks-financial-data-sources) · [LSEG API access](https://developers.lseg.com/en/api-catalog/refinitiv-data-platform/refinitiv-data-platform-apis/quick-start/quick-start-guide-for-refinitiv-data-platform) |
| `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[TotalSales]")` and `=CUBESETCOUNT(A1)` | Use Excel or a compatible OLAP engine to evaluate the cube or workbook data model. When `A1` contains a `CUBESET` formula, the count uses its evaluated set. The worksheet caption alone cannot determine its size. For a simple report, the application can provide a table of data or precomputed aggregates and use ordinary worksheet formulas over that table. [CUBEVALUE](https://support.microsoft.com/en-us/excel/functions/cubevalue-function) · [CUBESETCOUNT](https://support.microsoft.com/en-us/excel/functions/cubesetcount-function) |
| `=IMAGE("https://example.org/logo.png","Logo")` | Fresh evaluation of this image formula is outside the current scope. For a static logo, prepare the template with an embedded worksheet picture. See the [engine guide](README.md) for supported drawing preservation. [IMAGE](https://support.microsoft.com/en-us/excel/functions/image-function) |
| `=WEBSERVICE("https://example.org/data")` | Use application code to obtain the response and write it to a worksheet cell. A registered scalar .NET function can also supply the response text. Excel's own implementation uses Windows components. [WEBSERVICE](https://support.microsoft.com/en-us/excel/functions/webservice-function) |
| `=FORECAST.ETS(A13,B1:B12,A1:A12)`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, and `FORECAST.ETS.STAT` | Use Excel for fresh calculation. The formulas operate on the supplied series. Matching Excel's smoothing, seasonality selection, and statistics is a calculation implementation task. [Excel forecasting functions](https://support.microsoft.com/en-us/excel/functions/forecasting-functions-reference) |

The [RTD section](#real-time-data-rtd) covers the implemented Windows COM and application-provider paths. It includes setup, update behavior, and alternatives for remote servers and other platforms.

## Resetting saved calculation caches

A workbook-wide reset removes saved formula-cell results, data cached by linked worksheet charts and chart sheets, and saved images identified as chart previews. Chart references, literal series data, and authored pictures remain in the workbook. Only unused preview image parts are removed. A screenshot inserted as an ordinary picture remains an authored picture.

For example, save a copy for complete recalculation in Excel.

```csharp
workbook.SaveCopyAs("recalculate.xlsx", false,
    ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation);
```

The exported copy requests full recalculation on open. To keep the saved results and previews, select `NoReset` without a separate workbook-wide reset. For a headless export after reset, recalculate the formula cells. Open XML can render supported charts from direct worksheet references when their cached points are absent. Chart sources that depend on Excel-only features can require opening and saving in Excel first. [Chart series cache](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.numberingcache) · [ChartEx preview](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/416e664f-c6f6-4ed9-914b-4eaaa20724dd)

## Chart rendering

Select the Open XML SVG backend to export supported worksheet charts and chart sheets. The renderer uses saved chart caches before direct cell references. For example, editing a source value from 10 to 30 without updating the chart cache can still render 10. Open and save in Excel to refresh a stale cache. When there is no chart cache, a direct local A1 range can use the stored cell values instead.

Automatic axes and plot layouts are approximated. For example, the same column chart can use a different major tick unit or rotate category labels differently. A saved major unit or explicit label rotation overrides the corresponding automatic choice. Open XML renders supported ChartEx layouts from cached levels or local worksheet references. For example, a histogram with automatic binning can choose different boundaries than Excel. Save an explicit bin width or bin count to pin that setting. Filled maps require a local `IChartMapRegionSource`. For example, supply local polygon rings to render country or state labels from the workbook.

On Windows, `ExportChartImage` and `ExportChartSheetImage` return caller-owned `System.Drawing.Image` objects when a PNG encoder is supplied through `ExcelDataOperationsOptions.LegacyChartRasterEncoder`. For example, configure `SkiaChartRasterEncoder` before opening the workbook. Use the encoded methods for chart exports on Linux or macOS. [Image-returning chart methods](chart-export.md#image-returning-methods-on-windows)

The chart export guide contains the full coverage table, backend and format choices, and HTML examples. [Chart export](chart-export.md)

## PDF and print layout

The [PDF export guide](pdf-export.md) describes the page settings, worksheet formatting, drawings and charts supported by headless export. It also covers missing formula values, diagnostics and the differences observed against Microsoft Excel.
