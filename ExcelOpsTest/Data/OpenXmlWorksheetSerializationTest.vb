Imports System.IO
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlWorksheetSerializationTest
    Private Const SpreadsheetNamespace As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private Const ExtensionNamespace As String = "urn:compumaster:worksheet-save-test"

    ' Both save paths must make the standard namespace available to unprefixed SpreadsheetML and preserve extension payloads.
    <TestCase("", False)>
    <TestCase(SpreadsheetNamespace, False)>
    <TestCase("", True)>
    <TestCase(SpreadsheetNamespace, True)>
    <TestCase(ExtensionNamespace, True)>
    Public Sub SaveChangedWorksheetPreservesDefaultNamespaceAndExtensionContent(originalDefault As String, includeExtension As Boolean)
        Dim input = CreateWorkbook(originalDefault, includeExtension)
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(input, ReadOptions())
                workbook.WriteCellValue("Data", 0, 0, 3.0)
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(workbook.LookupCellValue(Of Double)("Data", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(2.0))
            End Using

            Using reopened As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, ReadOptions())
                Assert.That(reopened.LookupCellValue(Of Double)("Data", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(3.0))
                Assert.That(reopened.LookupCellValue(Of Double)("Data", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(2.0))
                Assert.That(reopened.LookupCellFormula("Data", 0, 1), [Is].EqualTo("A1+1"))
            End Using

            Using document = SpreadsheetDocument.Open(output, False),
                stream = document.WorkbookPart.WorksheetParts.Single().GetStream(FileMode.Open, FileAccess.Read)
                Dim root = XDocument.Load(stream).Root
                Dim ns As XNamespace = SpreadsheetNamespace
                Dim extensionNs As XNamespace = ExtensionNamespace
                Assert.That(root.GetDefaultNamespace().NamespaceName, [Is].EqualTo(SpreadsheetNamespace))
                Assert.That(root.Element(ns + "sheetData").Element(ns + "row").Elements(ns + "c").Count(), [Is].EqualTo(2))
                If includeExtension Then
                    Dim payload = root.Element(ns + "extLst").Element(ns + "ext").Element(extensionNs + "payload")
                    Assert.That(payload.Value, [Is].EqualTo("preserved"))
                    Assert.That(payload.Element(XName.Get("plain")), [Is].Not.Null)
                End If
            End Using
        Finally
            File.Delete(output)
        End Try
    End Sub

    Private Shared Function CreateWorkbook(defaultNamespace As String, includeExtension As Boolean) As Byte()
        Dim declaration = If(defaultNamespace = "", "", " xmlns=""" & defaultNamespace & """")
        Dim extension = If(includeExtension,
            "<x:extLst><x:ext uri=""" & ExtensionNamespace & """><ext:payload>preserved<plain xmlns="""" /></ext:payload></x:ext></x:extLst>", "")
        Dim xml = "<x:worksheet xmlns:x=""" & SpreadsheetNamespace & """ xmlns:ext=""" & ExtensionNamespace & """" & declaration & ">" &
            "<x:sheetData><x:row r=""1""><x:c r=""A1""><x:v>1</x:v></x:c>" &
            "<x:c r=""B1""><x:f>A1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData>" &
            extension & "</x:worksheet>"
        Using stream As New MemoryStream()
            Using document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)
                Dim book = document.AddWorkbookPart()
                Dim sheet = book.AddNewPart(Of WorksheetPart)()
                book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Data", .SheetId = 1UI, .Id = book.GetIdOfPart(sheet)}))
                book.Workbook.Save()
                Using contents As New MemoryStream(Encoding.UTF8.GetBytes(xml))
                    sheet.FeedData(contents)
                End Using
            End Using
            Return stream.ToArray()
        End Using
    End Function

    Private Shared Function ReadOptions() As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
    End Function
End Class
