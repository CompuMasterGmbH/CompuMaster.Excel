# CompuMaster.Excel.FreeSpireXls

A library to access and edit Excel files with common interface CompuMaster.Excel.ExcelOps for several Excel engines

Use FreeSpire.Xls for solutions targetting .NET Framework 4.8 or .NET 6 or higher

## Saving workbooks and templates

The workbook save methods support `.xlsx`, `.xltx`, `.xlsm`, `.xltm`, `.xls`, `.xlsb`, and `.ods`. Call `RemoveVbaProject()` before saving a workbook with VBA as `.xlsx`, `.xltx`, or `.ods`.

Spire can save a template that contains VBA as `.xltm` without file-open password encryption. Saving that combination with a file-open password raises `NotSupportedException`. Use Excel Interop for an encrypted `.xltm` with VBA.

Spire identifies ODS output in `META-INF/manifest.xml`. Use Excel Interop when an ODF reader requires the separate `mimetype` entry.

## PDF Export and Printing

The common `ExcelDataOperationsBase` methods export workbooks and individual worksheets through the Spire PDF renderer. They use the configured print areas unless the caller sets `ignorePrintAreas`. Page selections use zero-based printed page indexes. PDF rendering follows this Spire edition's licensing and conversion limits.

The print methods submit the rendered pages through a Windows printer driver. Use its Windows printer name when selecting a printer. A print-to-file target requires a driver that supports file output. Individual chart sheets do not support these operations.

## Quick & dirty engine comparison / why you shouldn't use MS Excel for all situations

For a full engine overview and comparison chart, please see https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/README.md

## Licensing

  * Please see license file in project directory
  * Pay attention to required licensing of the 3rd party components (commercial vs. community licensing, user licensing, etc.)

## Examples

### Quick-Start: Create a workbook and put some values and formulas, then output the result to console

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Create a workbook and put some values and formulas
workbook = new FreeSpireXlsDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
FirstSheetName = workbook.SheetNames()[0];
workbook.WriteCellValue<int>(FirstSheetName, 0, 0, 123);
workbook.WriteCellValue<double>(new ExcelCell(FirstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123);
workbook.WriteCellFormula(FirstSheetName, 0, 2, @"SUM(A1:B1)", true);

//Output table with formulas or alternatively with formatted cell value
formulasOrValues = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText);
System.Console.WriteLine(formulasOrValues.ToUIExcelTable());

//Output table with calculated or static values
values = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues);
System.Console.WriteLine(values.ToUIExcelTable());
```

leads to following output

```text
# |A  |B      |C
--+---+-------+-----------
1 |123|456,123|=SUM(A1:B1)

# |A  |B      |C
--+---+-------+-------
1 |123|456,123|579,123
```
