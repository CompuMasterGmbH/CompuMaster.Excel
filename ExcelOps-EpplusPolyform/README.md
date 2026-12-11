# CompuMaster.Excel.EpplusPolyformEdition

A library to access and edit Excel files with common interface CompuMaster.Excel.ExcelOps for several Excel engines

Use latest Epplus with Epplus Software's polyform license for solutions targetting .NET Framework 4.8 or .NET 6 or higher

## Quick & dirty engine comparison / why you shouldn't use MS Excel for all situations

For a full engine overview and comparison chart, please see https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/README.md

## Licensing

  * Please see license file in project directory
  * Pay attention to required licensing of the 3rd party components (commercial vs. community licensing, user licensing, etc.)

## Saving workbooks and templates

The destination extension selects the saved workbook type for `.xlsx`, `.xltx`, `.xlsm`, and `.xltm`. Call `RemoveVbaProject()` before saving a workbook with VBA to a macro-free format. Use a binary-capable engine for `.xls` or `.xlsb` files.

## Resetting saved calculation caches

Saving with `AlwaysResetCalculatedValuesForForcedCellRecalculation` clears saved formula results and linked chart caches in the output. It also removes identifiable chart previews and retains authored pictures and literal chart data. Excel can recalculate the result on open. Use `NoReset` to retain the saved values and previews.

## Formula results in HTML

The export now throws `MissingCalculatedCellValueException` by default when an exported formula has no cached result. Set `MissingFormulaResultText` to `""` to retain the previous blank display, or supply replacement text. Set `FormulaCalculationMode` to `CalculateIfMissing` to request evaluation of missing results.

## Examples

### Quick-Start: Create a workbook and put some values and formulas, then output the result to console

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Assign required license context for Epplus component
EpplusPolyformExcelDataOperations.LicenseContext = new EpplusPolyformExcelDataOperations.EpplusLicenseActivator(OfficeOpenXml.EPPlusLicenseType.NonCommercialPersonal, "Your Name");

//Create a workbook and put some values and formulas
workbook = new EpplusPolyformExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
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
