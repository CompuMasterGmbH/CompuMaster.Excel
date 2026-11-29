Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub OfflineExternalCaches_AreOptInAndTrackNewResultsFromTypedLinkValues()
        Using workbook = OpenOfflineCacheFixture(includeLinkValues:=True, savedFormulaResult:=Nothing)
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(AddressOf workbook.RecalculateAll).Message,
                        Does.Contain("External workbook [1] is unavailable"))
            Assert.That(workbook.HasMissingCachedFormulaResult("Results", 0, 1), [Is].True)

            Dim report = workbook.RecalculateAllWithCachedExternalReferences()
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(43.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(45.0))
            Assert.That(workbook.LookupCellValue(Of Boolean)("Results", 0, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].True)
            Assert.That(workbook.LookupCellValue(Of String)("Results", 0, 5, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("Saved text"))
            Assert.That(workbook.LookupCellValue(Of String)("Results", 0, 6, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("#N/A"))
            Dim linkUse = report.Single(Function(item) item.Cell.EndsWith("!B1", StringComparison.Ordinal))
            Assert.That(linkUse.Source, [Is].EqualTo(OpenXmlExternalFormulaCacheSource.ExternalLink))
            Assert.That(linkUse.ExternalLinkIndex, [Is].EqualTo(1))
            Assert.That(linkUse.SourceWorkbook, [Is].EqualTo("offline-source.xlsx"))
            Assert.That(linkUse.SourceCell, Does.EndWith("!A1"))
            Dim dependent = report.Single(Function(item) item.Cell.EndsWith("!C1", StringComparison.Ordinal))
            Assert.That(dependent.Source, [Is].EqualTo(OpenXmlExternalFormulaCacheSource.Precedent))
            Assert.That(dependent.SourceCell, [Is].EqualTo(linkUse.Cell))
            Assert.That(workbook.RecalculationRequired, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub OfflineExternalCaches_ReusesALocalFormulaResultOnlyWhenExplicitlyAllowed()
        Using workbook = OpenOfflineCacheFixture(includeLinkValues:=False, savedFormulaResult:="42")
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(Sub() workbook.RecalculateAllWithCachedExternalReferences()).Message,
                        Does.Contain("no supported stored value"))
            Dim report = workbook.RecalculateAllWithCachedExternalReferences(allowSavedFormulaResults:=True)
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(43.0))
            Assert.That(report.Single(Function(item) item.Cell.EndsWith("!B1", StringComparison.Ordinal)).Source,
                        [Is].EqualTo(OpenXmlExternalFormulaCacheSource.FormulaResult))
            Assert.That(report.Single(Function(item) item.Cell.EndsWith("!C1", StringComparison.Ordinal)).Source,
                        [Is].EqualTo(OpenXmlExternalFormulaCacheSource.Precedent))
        End Using
    End Sub

    <Test>
    Public Sub OfflineExternalCaches_AnAbsentValueNeverActsAsABlank()
        Using workbook = OpenOfflineCacheFixture(includeLinkValues:=False, savedFormulaResult:=Nothing)
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.RecalculateAllWithCachedExternalReferences(allowSavedFormulaResults:=True)).Message,
                Does.Contain("no supported stored value"))
            Assert.That(workbook.HasMissingCachedFormulaResult("Results", 0, 1), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult("Results", 0, 2), [Is].True)
        End Using
    End Sub

    Private Shared Function OpenOfflineCacheFixture(includeLinkValues As Boolean, savedFormulaResult As String) As OpenXmlExcelDataOperations
        Using output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = document.AddWorkbookPart()
                Dim worksheet = book.AddNewPart(Of WorksheetPart)()
                Dim link = book.AddNewPart(Of ExternalWorkbookPart)()
                Dim relationship = link.AddExternalRelationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
                    New Uri("offline-source.xlsx", UriKind.Relative))
                Dim source As New ExternalBook(New SheetNames(New SheetName With {.Val = "Input"})) With {.Id = relationship.Id}
                Dim row As New Row(ValueCell("A1", 10),
                    New Cell With {.CellReference = "B1", .CellFormula = New CellFormula("'[1]Input'!A1+A1"),
                        .CellValue = If(savedFormulaResult Is Nothing, Nothing, New CellValue(savedFormulaResult))},
                    New Cell With {.CellReference = "C1", .CellFormula = New CellFormula("B1+1")}) With {.RowIndex = 1UI}
                If includeLinkValues Then
                    source.Append(New SheetDataSet(New ExternalSheetData(New ExternalRow(
                        ExternalCacheCell("A1", CellValues.Number, "32"),
                        ExternalCacheCell("B1", CellValues.Number, "13"),
                        ExternalCacheCell("C1", CellValues.Boolean, "1"),
                        ExternalCacheCell("D1", CellValues.String, "Saved text"),
                        ExternalCacheCell("E1", CellValues.Error, "#N/A")) With {.RowIndex = 1UI}) With {.SheetId = 0UI}))
                    row.Append(
                        New Cell With {.CellReference = "D1", .CellFormula = New CellFormula("SUM('[1]Input'!A1:B1)")},
                        New Cell With {.CellReference = "E1", .CellFormula = New CellFormula("'[1]Input'!C1")},
                        New Cell With {.CellReference = "F1", .CellFormula = New CellFormula("'[1]Input'!D1")},
                        New Cell With {.CellReference = "G1", .CellFormula = New CellFormula("'[1]Input'!E1")})
                End If
                link.ExternalLink = New ExternalLink(source)
                worksheet.Worksheet = New Worksheet(New SheetData(row))
                book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Results", .SheetId = 1UI, .Id = book.GetIdOfPart(worksheet)}),
                    New ExternalReferences(New ExternalReference With {.Id = book.GetIdOfPart(link)}))
            End Using
            Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False, .DisableInitialCalculation = True}
            Return New OpenXmlExcelDataOperations(output.ToArray(), options)
        End Using
    End Function

    Private Shared Function ExternalCacheCell(address As String, type As CellValues, value As String) As ExternalCell
        Return New ExternalCell(New Xstring(value)) With {.CellReference = address, .DataType = type}
    End Function
End Class
