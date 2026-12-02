Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub VisualFiltersRoundTripFillFontAndIconCriteria(table As Boolean)
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:C6")
        Dim tableName = If(table, "VisualEntries", Nothing)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Fill", "Font", "Result"}, {"First", "Blue", 85}, {"Second", "Blue", 75},
                {"Third", "Other", 90}, {"Fourth", "Blue", 15}, {"Fifth", "Other", 100}
            })
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "A2:A5"), New ExcelCellFormatting With {.FillColor = System.Drawing.Color.Orange})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "B2:B3"), New ExcelCellFormatting With {.FontColor = System.Drawing.Color.Blue})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "B5"), New ExcelCellFormatting With {.FontColor = System.Drawing.Color.Blue})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "C2:C5"),
                New ExcelConditionalRule With {
                    .Type = "iconSet", .Visual = New ExcelConditionalVisual With {
                        .IconSet = "3TrafficLights1", .Thresholds = {
                            New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "0"),
                            New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "40"),
                            New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "70")
                        }
                    }
                })
            Dim filters = {
                ExcelVisualFilter.CellColor(0, New ExcelStyleColor(System.Drawing.Color.Orange)),
                ExcelVisualFilter.FontColor(1, New ExcelStyleColor(System.Drawing.Color.Blue)),
                ExcelVisualFilter.Icon(2, "3TrafficLights1", 2)
            }
            If table Then
                book.AddExcelTable(range, tableName)
                book.SetExcelTableVisualFilters("Sheet1", tableName, filters)
            Else
                book.SetWorksheetVisualFilters(range, filters)
            End If
            Assert.That(Enumerable.Range(1, 5).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim filter = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)(),
                                sheet.Worksheet.GetFirstChild(Of AutoFilter)())
                Assert.That(filter.Descendants(Of ColorFilter)().Count(), [Is].EqualTo(2))
                Assert.That(filter.Descendants(Of IconFilter)().Single().IconId.Value, [Is].EqualTo(2))
                Assert.That(file.WorkbookPart.WorkbookStylesPart.Stylesheet.DifferentialFormats.
                                Elements(Of DifferentialFormat)().Count(Function(style) style.Fill?.PatternFill IsNot Nothing), [Is].EqualTo(2))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                Dim stored = reopened.GetVisualFilters("Sheet1", tableName)
                Assert.That(stored.Select(Function(item) item.Criterion),
                            [Is].EqualTo({ExcelSortCriterion.CellColor, ExcelSortCriterion.FontColor, ExcelSortCriterion.Icon}))
                Assert.That(stored(0).Color.Rgb.Value.ToArgb(), [Is].EqualTo(System.Drawing.Color.Orange.ToArgb()))
                reopened.WriteCellValue("Sheet1", 4, 2, 95)
                If table Then
                    reopened.ReapplyExcelTableValueFilters("Sheet1", tableName)
                Else
                    reopened.ReapplyWorksheetValueFilters("Sheet1")
                End If
                Assert.That(Enumerable.Range(1, 5).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2, 4}))
                Dim clear = {ExcelVisualFilter.CellColor(0, Nothing), ExcelVisualFilter.NoIcon(2)}
                If table Then
                    reopened.SetExcelTableVisualFilters("Sheet1", tableName, clear)
                Else
                    reopened.SetWorksheetVisualFilters(range, clear)
                End If
                Assert.That(Enumerable.Range(1, 5).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({5}))
            End Using
        End Using
    End Sub

End Class
