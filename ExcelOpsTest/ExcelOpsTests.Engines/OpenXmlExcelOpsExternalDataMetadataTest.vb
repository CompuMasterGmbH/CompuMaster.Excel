Imports System.IO
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub ExternalDataMetadataEditsPreserveQueriesModelsProviderFieldsAndSavedCubeResults()
        Const modelContentType = "application/vnd.openxmlformats-officedocument.model+data"
        Const credentialPlaceholder = "synthetic-placeholder"
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True
        }
        Dim modelBytes As Byte() = {12, 72, 0, 5, 33}
        Dim mashupBytes = Encoding.UTF8.GetBytes("<DataMashup xmlns=""http://schemas.microsoft.com/DataMashup"">dGVzdA==</DataMashup>")
        Using input As New MemoryStream(), output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteCellFormula("Sheet1", 0, 0, "CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[Amount]"")", False)
                book.WriteRangeValues(New ExcelRange("Sheet1", "C1:C2").AddressStart, New Object(,) {{"Orders"}, {17}})
                book.SaveCopyTo(input, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            input.Position = 0
            Dim queryUri As Uri
            Dim modelUri As Uri
            Dim mashupUri As Uri
            Dim queryRelationship As String
            Dim modelRelationship As String
            Dim command As String = "SELECT [Amount] FROM [Synthetic]"
            Using document = SpreadsheetDocument.Open(input, True)
                Dim book = document.WorkbookPart
                Dim sheet = book.WorksheetParts.Single()
                Dim saved = sheet.Worksheet.Descendants(Of Cell)().Single(Function(cell) cell.CellReference.Value = "A1")
                saved.CellValue = New CellValue("17")
                Dim connection = book.AddNewPart(Of ConnectionsPart)()
                connection.Connections = New Connections(
                    New Connection(New DatabaseProperties With {.Connection = "Provider=Microsoft.Mashup.OleDb.1;Password=" & credentialPlaceholder,
                                                                .Command = command}) With {
                                                                .Id = 1UI, .Name = "Synthetic query", .Type = 5UI, .RefreshedVersion = CByte(6)},
                    New Connection(New DatabaseProperties With {.Connection = "Provider=MSOLAP;Data Source=Synthetic"}, New OlapProperties()) With {
                                                                .Id = 2UI, .Name = "Synthetic OLAP", .Type = 5UI, .RefreshedVersion = CByte(6)})
                connection.Connections.Save()
                Dim query = sheet.AddNewPart(Of QueryTablePart)()
                query.QueryTable = New QueryTable With {.Name = "SyntheticReport", .ConnectionId = 1UI}
                query.QueryTable.Save()
                queryUri = query.Uri
                queryRelationship = sheet.GetIdOfPart(query)
                Dim model = book.AddExtendedPart("http://schemas.microsoft.com/office/2007/06/relationships/model", modelContentType, ".data")
                Using content As New MemoryStream(modelBytes, False)
                    model.FeedData(content)
                End Using
                modelUri = model.Uri
                modelRelationship = book.GetIdOfPart(model)
                Dim mashup = book.AddCustomXmlPart(CustomXmlPartType.CustomXml)
                Using content As New MemoryStream(mashupBytes, False)
                    mashup.FeedData(content)
                End Using
                mashupUri = mashup.Uri
                sheet.Worksheet.Save()
                book.Workbook.Save()
            End Using

            input.Position = 0
            Using book As New OpenXmlExcelDataOperations(input, options)
                Dim info = book.GetWorkbookExternalData()
                Assert.That(info.HasPowerQuery, [Is].True)
                Assert.That(info.HasDataModel, [Is].True)
                Assert.That(info.Connections.Single(Function(item) item.Id = 1UI).IsPowerQuery, [Is].True)
                Assert.That(info.Connections.Single(Function(item) item.Id = 2UI).IsOlap, [Is].True)
                Assert.That(info.QueryTables.Single().ConnectionId, [Is].EqualTo(1UI))
                Assert.That(info.QueryTables.Single().SheetName, [Is].EqualTo("Sheet1"))
                book.SetWorkbookConnectionRefreshOptions(1, refreshOnLoad:=True, backgroundRefresh:=True, refreshIntervalMinutes:=10UI)
                book.WriteCellValue("Sheet1", 2, 0, 5)
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(17))
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using

            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, False)
                Dim book = document.WorkbookPart
                Dim query = book.WorksheetParts.Single().GetPartById(queryRelationship)
                Assert.That(query.Uri, [Is].EqualTo(queryUri))
                Assert.That(DirectCast(query, QueryTablePart).QueryTable.ConnectionId.Value, [Is].EqualTo(1UI))
                Dim model = book.GetPartById(modelRelationship)
                Assert.That(model.Uri, [Is].EqualTo(modelUri))
                Assert.That(ReadExternalMetadataTestPart(model), [Is].EqualTo(modelBytes))
                Assert.That(ReadExternalMetadataTestPart(book.CustomXmlParts.Single(Function(part) part.Uri = mashupUri)), [Is].EqualTo(mashupBytes))
                Dim connection = book.ConnectionsPart.Connections.Elements(Of Connection)().First()
                Assert.That(connection.RefreshOnLoad.Value, [Is].True)
                Assert.That(connection.Background.Value, [Is].True)
                Assert.That(connection.Interval.Value, [Is].EqualTo(10UI))
                Assert.That(connection.DatabaseProperties.Command.Value, [Is].EqualTo(command))
                Assert.That(connection.DatabaseProperties.Connection.Value, Does.EndWith(credentialPlaceholder))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.LookupCellValue(Of Double)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(17))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExternalDataInventoryFindsAConnectionOnlyPowerQueryPayload()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, True)
                Dim part = document.WorkbookPart.AddCustomXmlPart(CustomXmlPartType.CustomXml)
                Using bytes As New MemoryStream(Encoding.UTF8.GetBytes("<DataMashup xmlns=""http://schemas.microsoft.com/DataMashup""/>"), False)
                    part.FeedData(bytes)
                End Using
            End Using
            output.Position = 0
            Using book As New OpenXmlExcelDataOperations(output, options)
                Dim info = book.GetWorkbookExternalData()
                Assert.That(info.HasPowerQuery, [Is].True)
                Assert.That(info.Connections, [Is].Empty)
                Assert.That(info.HasDataModel, [Is].False)
            End Using
        End Using
    End Sub

    Private Shared Function ReadExternalMetadataTestPart(part As OpenXmlPart) As Byte()
        Using input = part.GetStream(FileMode.Open, FileAccess.Read), output As New MemoryStream()
            input.CopyTo(output)
            Return output.ToArray()
        End Using
    End Function

End Class
