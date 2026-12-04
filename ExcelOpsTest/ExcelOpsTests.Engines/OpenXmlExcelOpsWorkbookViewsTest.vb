Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub SavedWorkbookWindowsAndCustomViewsReadAndRoundTripIndependently()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim customId = Guid.NewGuid()
        Dim storedId = customId.ToString("B").ToUpperInvariant()
        Using input As New MemoryStream(), output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.AddSheet("Report")
                book.SelectSheet("Sheet1")
                book.SetWorksheetZoom("Sheet1", 85)
                book.SaveCopyTo(input, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            input.Position = 0
            Using document = SpreadsheetDocument.Open(input, True)
                Dim book = document.WorkbookPart
                Dim sheets = book.Workbook.Sheets.Elements(Of Sheet)().ToArray()
                book.Workbook.BookViews.AppendChild(New WorkbookView With {.ActiveTab = 1UI})
                book.Workbook.AddChild(New CustomWorkbookViews(New CustomWorkbookView With {
                    .Name = "Saved report", .Guid = storedId, .ActiveSheetId = sheets(1).SheetId.Value,
                    .IncludePrintSettings = True, .IncludeHiddenRowColumn = False
                }))
                Dim report = DirectCast(book.GetPartById(sheets(1).Id.Value), WorksheetPart)
                report.Worksheet.AddChild(New CustomSheetViews(New CustomSheetView With {.Guid = storedId, .Scale = 110UI}))
                report.Worksheet.Save()
                book.Workbook.Save()
            End Using

            input.Position = 0
            Using book As New OpenXmlExcelDataOperations(input, options)
                Assert.That(book.GetWorkbookViews().Select(Function(view) view.ActiveSheet), [Is].EqualTo({"Sheet1", "Report"}))
                Assert.That(book.GetWorksheetZoom("Sheet1"), [Is].EqualTo(85))
                Assert.That(book.GetCustomWorkbookViews().Single().Worksheets, [Is].EqualTo({"Report"}))
                book.SetWorksheetZoom("Sheet1", 135, 1)
                book.SelectSheetInWorkbookView("Sheet1", 1)
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(output)
            output.Position = 0
            Using book As New OpenXmlExcelDataOperations(output, options)
                Assert.That(book.GetWorkbookViews().Select(Function(view) view.ActiveSheet), [Is].EqualTo({"Sheet1", "Sheet1"}))
                Assert.That(book.GetWorksheetZoom("Sheet1"), [Is].EqualTo(85))
                Assert.That(book.GetWorksheetZoom("Sheet1", 1), [Is].EqualTo(135))
                Dim custom = book.GetCustomWorkbookViews().Single()
                Assert.That(custom.Id, [Is].EqualTo(customId))
                Assert.That(custom.ActiveSheet, [Is].EqualTo("Report"))
                Assert.That(custom.IncludesPrintSettings, [Is].True)
                Assert.That(custom.IncludesHiddenRowsAndColumns, [Is].False)
            End Using
        End Using
    End Sub

End Class
