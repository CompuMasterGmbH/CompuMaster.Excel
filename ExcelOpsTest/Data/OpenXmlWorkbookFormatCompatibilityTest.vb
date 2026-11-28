Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlWorkbookFormatCompatibilityTest

    Private Shared ReadOnly Options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
        .DisableCalculationEngine = False
    }

    <Test>
    Public Sub Excel2003XmlPreservesSparseCellsCachedFormulasDatesAndMerges()
        Dim xml = <?xml version="1.0"?>
                  <ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">
                      <ss:Styles>
                          <ss:Style ss:ID="date"><ss:NumberFormat ss:Format="yyyy-mm-dd"/></ss:Style>
                      </ss:Styles>
                      <ss:Worksheet ss:Name="Summary">
                          <ss:Table>
                              <ss:Row>
                                  <ss:Cell ss:Formula="=Inputs!R[1]C+1"><ss:Data ss:Type="Number">85</ss:Data></ss:Cell>
                              </ss:Row>
                              <ss:Row>
                                  <ss:Cell ss:Index="2" ss:MergeAcross="1"><ss:Data ss:Type="String">merged</ss:Data></ss:Cell>
                                  <ss:Cell><ss:Data ss:Type="Boolean">1</ss:Data></ss:Cell>
                              </ss:Row>
                              <ss:Row><ss:Cell ss:Formula="=&quot;R1C1&quot;"><ss:Data ss:Type="String">R1C1</ss:Data></ss:Cell></ss:Row>
                          </ss:Table>
                          <x:WorksheetOptions><x:Selected/></x:WorksheetOptions>
                      </ss:Worksheet>
                      <ss:Worksheet ss:Name="Inputs">
                          <ss:Table>
                              <ss:Row><ss:Cell><ss:Data ss:Type="Number">42</ss:Data></ss:Cell></ss:Row>
                              <ss:Row><ss:Cell ss:Formula="=SUM(R[-1]:R[-1])*2"><ss:Data ss:Type="Number">84</ss:Data></ss:Cell></ss:Row>
                              <ss:Row ss:Index="4"><ss:Cell ss:Index="3"><ss:Data ss:Type="String">sparse</ss:Data></ss:Cell></ss:Row>
                              <ss:Row><ss:Cell ss:StyleID="date"><ss:Data ss:Type="DateTime">2024-01-01T00:00:00.000</ss:Data></ss:Cell></ss:Row>
                          </ss:Table>
                      </ss:Worksheet>
                  </ss:Workbook>
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(Encoding.UTF8.GetBytes(xml.ToString()), Options)
                Assert.That(workbook.SelectedSheetName(), [Is].EqualTo("Summary"))
                Assert.That(workbook.LookupCellValue(Of String)("Inputs", 3, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("sparse"))
                Assert.That(workbook.LookupCellValue(Of DateTime)("Inputs", 4, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(New DateTime(2024, 1, 1)))
                Assert.That(workbook.LookupCellFormat("Inputs", 4, 0), [Is].EqualTo("yyyy-mm-dd"))
                Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(85))
                Assert.That(workbook.MergedCells("Summary").Count, [Is].EqualTo(1))
                Assert.That(workbook.LookupCellValue(Of Boolean)("Summary", 1, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].True)
                Assert.That(workbook.LookupCellValue(Of String)("Summary", 2, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("R1C1"))
                workbook.WriteCellValue("Inputs", 0, 0, 50)
                workbook.SaveCopyAs(path, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using saved As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, Options)
                Assert.That(saved.LookupCellValue(Of Double)("Summary", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(101))
                Assert.That(saved.LookupCellValue(Of String)("Summary", 2, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("R1C1"))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub FlatOpcImportUsesTheSameWorkbookReadPath()
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using source As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
                source.WriteCellValue("Sheet1", 0, 0, 73)
                source.Save()
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Dim bytes = Encoding.Unicode.GetBytes(document.ToFlatOpcDocument().ToString())
                Using workbook As New OpenXmlExcelDataOperations(bytes, Options)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(73))
                End Using
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub StrictPackagePreservesCellAndFormulaValuesWhenSaved()
        Const transitional As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Const strict As String = "http://purl.oclc.org/ooxml/spreadsheetml/main"
        Const officeRelationships As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Const strictRelationships As String = "http://purl.oclc.org/ooxml/officeDocument/relationships"
        Dim input = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Dim result = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using source As New OpenXmlExcelDataOperations(input, OpenMode.CreateFile,
                    New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False})
                source.WriteCellValue("Sheet1", 0, 0, 21)
                source.WriteCellFormula("Sheet1", 0, 1, "A1*2", False)
                source.Save(recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using archive = ZipFile.Open(input, ZipArchiveMode.Update)
                For Each entry In archive.Entries.Where(Function(item) item.Name.EndsWith(".xml", StringComparison.Ordinal) OrElse
                                                         item.Name.EndsWith(".rels", StringComparison.Ordinal))
                    Using content = entry.Open()
                        Dim markup As String
                        Using reader As New StreamReader(content, Encoding.UTF8, True, 1024, leaveOpen:=True)
                            markup = reader.ReadToEnd().Replace(transitional, strict).Replace(officeRelationships, strictRelationships)
                        End Using
                        content.Position = 0
                        content.SetLength(0)
                        Using writer As New StreamWriter(content, New UTF8Encoding(False))
                            writer.Write(markup)
                        End Using
                    End Using
                Next
            End Using
            Using workbook As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, Options)
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
                workbook.WriteCellValue("Sheet1", 0, 0, 37)
                workbook.SaveCopyAs(result, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using saved As New OpenXmlExcelDataOperations(result, OpenMode.OpenExistingFile, Options)
                Assert.That(saved.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(74))
            End Using
        Finally
            File.Delete(result)
            File.Delete(input)
        End Try
    End Sub

    <Test>
    Public Sub XlamIsSavedAndReopenedAsAddIn()
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlam")
        Try
            Using created As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
                created.WriteCellValue("Sheet1", 0, 0, 73)
                created.Save()
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Assert.That(document.DocumentType, [Is].EqualTo(SpreadsheetDocumentType.AddIn))
            End Using
            Using read As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, Options)
                Assert.That(read.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(73))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

End Class
