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

    <Test>
    Public Sub ExcelWorksheetErrors_ExposesUnavailableLinksAndLetsIfErrorHandleThem()
        Using workbook = OpenOfflineCacheFixture(False, Nothing)
            workbook.WriteCellFormula("Results", 0, 7, "IFERROR('[1]Input'!A1,99)", immediatelyCalculateCellValue:=False)
            Dim uses = workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks,
                                               OpenXmlCalculationCompatibility.ExcelWorksheetErrors)
            Assert.That(workbook.LookupCellValue(Of String)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("#REF!"))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(99.0))
            Assert.That(uses.Any(Function(item) item.Cell.EndsWith("!B1", StringComparison.Ordinal) AndAlso
                item.Source = OpenXmlExternalFormulaCacheSource.UnavailableExternalReference AndAlso item.ExternalLinkIndex.GetValueOrDefault() = 1), [Is].True)
            Assert.That(workbook.RecalculationRequired, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub ExternalReferencePolicies_ChooseLiveOrSavedValuesAndReleaseAutoOpenedSources()
        Dim directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))
        System.IO.Directory.CreateDirectory(directory)
        Try
            Dim bookPath = Path.Combine(directory, "consumer.xlsx")
            Dim sourcePath = Path.Combine(directory, "offline-source.xlsx")
            Dim session As New ExcelFormulaSession()
            Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
                .DisableCalculationEngine = False, .DisableInitialCalculation = True, .FormulaSession = session
            }
            Using consumer = OpenOfflineCacheFixture(True, Nothing, bookPath, options)
                ' The workbook contains a saved link value of 32 and a local input of 10.
                Dim uses = consumer.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks)
                Assert.That(uses.Select(Function(item) item.Source), Does.Contain(OpenXmlExternalFormulaCacheSource.ExternalLink))
                Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42.0))
                Dim missing = Assert.Throws(Of FileNotFoundException)(
                    Sub() consumer.RecalculateAll(OpenXmlExternalReferenceMode.OpenLinkedWorkbooks))
                Assert.That(missing.FileName, [Is].EqualTo(sourcePath))

                CreateExternalPolicySource(sourcePath)
                Dim original = File.ReadAllBytes(sourcePath)
                uses = consumer.RecalculateSheet("Results", OpenXmlExternalReferenceMode.OpenLinkedWorkbooks)
                Assert.That(uses, [Is].Empty)
                Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(50.0))
                Assert.That(File.ReadAllBytes(sourcePath), [Is].EqualTo(original))

                ' Reopening the same path in the session also checks that the automatic source was unregistered.
                Using live As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim cell As New ExcelCell("Results", 0, 1, ExcelCell.ValueTypes.All)
                    uses = consumer.RecalculateCell(cell, OpenXmlExternalReferenceMode.UseCachedLinkValues)
                    Assert.That(uses, [Is].Not.Empty)
                    Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42.0))

                    uses = consumer.RecalculateCell("Results", 0, 2, OpenXmlExternalReferenceMode.PreferOpenWorkbooks)
                    Assert.That(uses, [Is].Empty)
                    Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(51.0))
                    consumer.WriteCellFormula("Results", 0, 7, "COUNTIF('[1]Input'!A1:B1,"">0"")", immediatelyCalculateCellValue:=False)
                    consumer.RecalculateCell("Results", 0, 7, OpenXmlExternalReferenceMode.PreferOpenWorkbooks)
                    Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(2.0))
                    consumer.RecalculateAll(OpenXmlExternalReferenceMode.OpenLinkedWorkbooks)
                    Assert.That(live.IsClosed, [Is].False)
                End Using
            End Using
        Finally
            System.IO.Directory.Delete(directory, recursive:=True)
        End Try
    End Sub

    <Test>
    Public Sub ExternalReferencePolicies_ReportOmittedCellsFromAUsableSheetCacheAsBlank()
        Using workbook = OpenOfflineCacheFixture(True, Nothing)
            workbook.WriteCellFormula("Results", 0, 7, "ISBLANK('[1]Input'!F1)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 0, 8, "'[1]Input'!F1+1", immediatelyCalculateCellValue:=False)
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.RecalculateAllWithCachedExternalReferences()).Message, Does.Contain("no supported stored value"))

            Dim uses = workbook.RecalculateAll(OpenXmlExternalReferenceMode.UseCachedLinkValues)
            Assert.That(workbook.LookupCellValue(Of Boolean)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].True)
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 8, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(1.0))
            Dim blank = uses.Single(Function(item) item.Cell.EndsWith("!H1", StringComparison.Ordinal))
            Assert.That(blank.Source, [Is].EqualTo(OpenXmlExternalFormulaCacheSource.ExternalLinkBlank))
            Assert.That(blank.SourceCell, Does.EndWith("!F1"))
        End Using
    End Sub

    <TestCase(False, False)>
    <TestCase(True, True)>
    Public Sub ExternalReferencePolicies_RequireCacheDataWhenTheSheetIsMissingOrRefreshFailed(
        includeLinkValues As Boolean, refreshError As Boolean)
        Using workbook = OpenOfflineCacheFixture(includeLinkValues, Nothing, refreshError:=refreshError)
            workbook.WriteCellFormula("Results", 0, 7, "ISBLANK('[1]Input'!F1)", immediatelyCalculateCellValue:=False)
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.RecalculateCell("Results", 0, 7, OpenXmlExternalReferenceMode.PreferOpenWorkbooks)).Message,
                Does.Contain("no supported stored value"))
        End Using
    End Sub

    <Test>
    Public Sub ExternalReferencePolicies_SearchWholeColumnsUsingTheExternalSheetCache()
        Using workbook = OpenOfflineCacheFixture(True, Nothing)
            workbook.WriteCellFormula("Results", 0, 7, "VLOOKUP(32,'[1]Input'!A:B,2,FALSE)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 1, 7, "COUNTIF('[1]Input'!A:A,"""")", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 0, 8, "HLOOKUP(13,'[1]Input'!1:2,1,FALSE)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 1, 8, "HLOOKUP(32,'[1]Input'!1:2,1,FALSE)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 0, 9, "VLOOKUP(32,'[1]Input'!A1:B65536,2,FALSE)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Results", 1, 9, "VLOOKUP(0,'[1]Input'!A1:B65536,2,FALSE)", immediatelyCalculateCellValue:=False)
            Dim uses = workbook.RecalculateAll(OpenXmlExternalReferenceMode.UseCachedLinkValues)
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(13.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 1, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(1048575.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 8, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(13.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 1, 8, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(32.0))
            Assert.That(uses.Select(Function(item) item.Source), Does.Contain(OpenXmlExternalFormulaCacheSource.ExternalLinkRange))
            Assert.That(uses.Where(Function(item) item.Cell.EndsWith("!I1", StringComparison.Ordinal)).Count(), [Is].EqualTo(2))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 9, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(13.0))
            Assert.That(workbook.LookupCellValue(Of String)("Results", 1, 9, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("#N/A"))
            Dim boundedRange = uses.Single(Function(item) item.Cell.EndsWith("!J1", StringComparison.Ordinal) AndAlso
                                           item.Source = OpenXmlExternalFormulaCacheSource.ExternalLinkRange)
            Assert.That(boundedRange.SourceCell, Does.EndWith("!A1:A65536"))
        End Using
    End Sub

    <TestCase("COUNTIF('[1]Input'!A1:B1,"">0"")", 2.0)>
    <TestCase("COUNTIFS('[1]Input'!A1:B1,"">0"")", 2.0)>
    <TestCase("SUMIF('[1]Input'!A1:B1,"">0"")", 45.0)>
    <TestCase("SUMIFS('[1]Input'!A1:B1,'[1]Input'!A1:B1,"">0"")", 45.0)>
    <TestCase("AVERAGEIF('[1]Input'!A1:B1,"">0"")", 22.5)>
    <TestCase("AVERAGEIFS('[1]Input'!A1:B1,'[1]Input'!A1:B1,"">0"")", 22.5)>
    <TestCase("MINIFS('[1]Input'!A1:B1,'[1]Input'!A1:B1,"">0"")", 13.0)>
    <TestCase("MAXIFS('[1]Input'!A1:B1,'[1]Input'!A1:B1,"">0"")", 32.0)>
    Public Sub ExternalReferencePolicies_MatchExcelClosedBookCriteriaErrorsOrCalculateFromTheCache(
        formula As String, expectedFromCache As Double)
        Using workbook = OpenOfflineCacheFixture(True, Nothing)
            workbook.WriteCellFormula("Results", 0, 7, formula, immediatelyCalculateCellValue:=False)
            workbook.RecalculateCell("Results", 0, 7, OpenXmlExternalReferenceMode.PreferOpenWorkbooks, throwExceptionOnCalculationError:=False)
            Assert.That(workbook.LookupCellValue(Of String)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("#VALUE!"))

            Dim uses = workbook.RecalculateCell("Results", 0, 7, OpenXmlExternalReferenceMode.UseCachedLinkValues)
            Assert.That(uses.Select(Function(item) item.Source), Does.Contain(OpenXmlExternalFormulaCacheSource.ExternalLink))
            Assert.That(workbook.LookupCellValue(Of Double)("Results", 0, 7, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(expectedFromCache))
        End Using
    End Sub

    <Test>
    Public Sub ExternalReferencePolicies_MarkCommittedCachedErrorsForRecalculation()
        Using workbook = OpenOfflineCacheFixture(True, Nothing)
            workbook.RecalculationRequired = False
            Assert.That(Assert.Throws(Of InvalidOperationException)(
                Sub() workbook.RecalculateCell("Results", 0, 6, OpenXmlExternalReferenceMode.UseCachedLinkValues)).Message,
                Does.Contain("#N/A"))
            Assert.That(workbook.RecalculationRequired, [Is].True)
            Assert.That(workbook.LookupCellValue(Of String)("Results", 0, 6, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("#N/A"))
        End Using
    End Sub

    <Test>
    Public Sub ExternalReferencePolicies_ResolveNestedPathsWithoutAnApplicationSession()
        Dim directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))
        Dim inputDirectory = Path.Combine(directory, "nested")
        System.IO.Directory.CreateDirectory(inputDirectory)
        Try
            Dim consumerPath = Path.Combine(directory, "consumer.xlsx")
            Dim sourcePath = Path.Combine(directory, "offline-source.xlsx")
            Dim nestedPath = Path.Combine(inputDirectory, "input.xlsx")
            CreateExternalPolicySource(sourcePath, "nested/input.xlsx")
            Using consumer = OpenOfflineCacheFixture(True, Nothing, consumerPath)
                Dim missing = Assert.Throws(Of FileNotFoundException)(
                    Sub() consumer.RecalculateCell("Results", 0, 1, OpenXmlExternalReferenceMode.OpenLinkedWorkbooks))
                Assert.That(missing.FileName, [Is].EqualTo(nestedPath))

                CreateExternalPolicySource(nestedPath)
                consumer.RecalculateCell("Results", 0, 1, OpenXmlExternalReferenceMode.OpenLinkedWorkbooks)
                Assert.That(consumer.LookupCellValue(Of Double)("Results", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(51.0))
            End Using
        Finally
            System.IO.Directory.Delete(directory, recursive:=True)
        End Try
    End Sub

    Private Shared Sub CreateExternalPolicySource(path As String, Optional linkedSource As String = Nothing)
        Using document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook)
            Dim book = document.AddWorkbookPart()
            Dim worksheet = book.AddNewPart(Of WorksheetPart)()
            worksheet.Worksheet = New Worksheet(New SheetData(
                New Row(New Cell With {.CellReference = "A1", .CellFormula = New CellFormula(If(linkedSource Is Nothing, "A2*2", "'[1]Input'!A1+1")),
                            .CellValue = New CellValue("2")},
                        ValueCell("B1", 4)) With {.RowIndex = 1UI},
                New Row(ValueCell("A2", 20)) With {.RowIndex = 2UI}))
            book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Input", .SheetId = 1UI, .Id = book.GetIdOfPart(worksheet)}))
            If linkedSource IsNot Nothing Then
                Dim link = book.AddNewPart(Of ExternalWorkbookPart)()
                Dim relationship = link.AddExternalRelationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
                    New Uri(linkedSource, UriKind.Relative))
                link.ExternalLink = New ExternalLink(New ExternalBook(New SheetNames(New SheetName With {.Val = "Input"})) With {.Id = relationship.Id})
                book.Workbook.ExternalReferences = New ExternalReferences(New ExternalReference With {.Id = book.GetIdOfPart(link)})
            End If
        End Using
    End Sub

    Private Shared Function OpenOfflineCacheFixture(includeLinkValues As Boolean, savedFormulaResult As String,
                                                    Optional path As String = Nothing, Optional options As ExcelDataOperationsOptions = Nothing,
                                                    Optional refreshError As Boolean = False) As OpenXmlExcelDataOperations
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
                        ExternalCacheCell("E1", CellValues.Error, "#N/A")) With {.RowIndex = 1UI}) With {.SheetId = 0UI, .RefreshError = refreshError}))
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
            options = If(options, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
                .DisableCalculationEngine = False, .DisableInitialCalculation = True
            })
            If path Is Nothing Then Return New OpenXmlExcelDataOperations(output.ToArray(), options)
            File.WriteAllBytes(path, output.ToArray())
            Return New OpenXmlExcelDataOperations(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
        End Using
    End Function

    Private Shared Function ExternalCacheCell(address As String, type As CellValues, value As String) As ExternalCell
        Return New ExternalCell(New Xstring(value)) With {.CellReference = address, .DataType = type}
    End Function
End Class
