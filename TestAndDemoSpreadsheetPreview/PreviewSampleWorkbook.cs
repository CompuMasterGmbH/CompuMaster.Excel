using System.Drawing;
using CompuMaster.Excel.ExcelOps;

namespace SpreadsheetPreviewSample;

internal static class PreviewSampleWorkbook
{
    internal static OpenXmlExcelDataOperations Create()
    {
        var workbook = new OpenXmlExcelDataOperations(
            file: null,
            ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile)
            {
                DisableCalculationEngine = false,
            });

        try
        {
            const string summary = "Quarterly summary";
            workbook.RenameWorksheet("Sheet1", summary, updateFormulasAndReferences: true);
            workbook.SetColumnWidth(summary, 0, 25);
            workbook.SetColumnWidth(summary, 4, 25);
            workbook.SetFrozenPanes(summary, 2, 1);
            workbook.WriteCellValue(summary, 0, 0, "Equipment budget");
            string[] headings = { "Team", "Q1", "Q2", "Q3", "Subtotal" };
            for (var column = 0; column < headings.Length; column++)
                workbook.WriteCellValue(summary, 1, column, headings[column]);
            workbook.ApplyCellFormatting(new ExcelRange(summary, "A2:E2"), new ExcelCellFormatting
            {
                Bold = true,
                FillColor = Color.FromArgb(210, 230, 240),
            });

            for (var row = 2; row < 38; row++)
            {
                workbook.WriteCellValue(summary, row, 0, $"Team {row - 1:00}");
                workbook.WriteCellValue(summary, row, 1, row * 120);
                workbook.WriteCellValue(summary, row, 2, row * 110);
                workbook.WriteCellValue(summary, row, 3, row * 105);
                workbook.WriteCellFormula(summary, row, 4, $"SUM(B{row + 1}:D{row + 1})", row < 36);
            }
            workbook.ApplyCellFormatting(new ExcelRange(summary, "B3:E38"), new ExcelCellFormatting
            {
                NumberFormat = "#,##0",
            });

            const string notes = "Notes";
            workbook.AddSheet(notes);
            workbook.SetColumnWidth(notes, 0, 42);
            workbook.WriteCellValue(notes, 0, 0, "Illustrative figures in currency units.");
            workbook.WriteCellValue(notes, 1, 0, "The last two totals have no stored result.");
            return workbook;
        }
        catch
        {
            workbook.Dispose();
            throw;
        }
    }
}
