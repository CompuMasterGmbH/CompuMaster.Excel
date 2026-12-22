using System;
using System.IO;
using CompuMaster.Excel.ExcelOps;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;
#if NET8_0_OR_GREATER
using NPOI.HSSF.UserModel;
#endif

// Referencing a public Math.NET type also detects duplicate compile assets (CS0433).
var assembly = typeof(MathNet.Numerics.SpecialFunctions).Assembly.GetName();
bool signed = assembly.GetPublicKeyToken() is { Length: > 0 };
if (signed != (args[0] is "Signed" or "SignedApi"))
    throw new InvalidOperationException($"Unexpected Math.NET identity for {args[0]}: {assembly}.");

#if SIGNED_API
// CS0012 if adding the importer changes the identity of the library's return type.
if (Matrices.Identity().Determinant() != 1)
    throw new InvalidOperationException("Unexpected determinant from the signed library.");
#endif

using var xml = new OpenXmlExcelDataOperations(null, OpenMode.CreateFile,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) { DisableCalculationEngine = false });
xml.WriteCellFormula("Sheet1", 0, 0, "BESSELK(681,2)", true);
var bessel = xml.LookupCellValueAsObject("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly);
if (bessel is not double value || !(Math.Abs(value - 8.475e-298) < 1e-301))
    throw new InvalidOperationException($"Unexpected Open XML result: {bessel}.");

#if NET8_0_OR_GREATER
using var book = new HSSFWorkbook();
var sheet = book.CreateSheet("Data");
for (int r = 0; r < 2; r++)
{
    var row = sheet.CreateRow(r);
    row.CreateCell(0).SetCellValue(2d * r + 1);
    row.CreateCell(1).SetCellValue(2d * r + 2);
}
var formula = sheet.GetRow(0).CreateCell(2);
formula.SetCellFormula("MDETERM(A1:B2)");
book.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
if (!(Math.Abs(formula.NumericCellValue + 2) < 1e-10))
    throw new InvalidOperationException("Unexpected NPOI determinant.");

using var input = new MemoryStream();
book.Write(input, true);
input.Position = 0;
using var result = NpoiWorkbookImporter.ImportWorkbook(input);
if (result.Report.FormulaCount != 1)
    throw new InvalidOperationException("The importer did not retain the formula.");
#endif

Console.WriteLine($"Package consumer passed on {Environment.Version} with {assembly}.");
