Imports System.Globalization
Imports System.Xml
Imports ClosedXML.Excel
Imports DocumentFormat.OpenXml.Packaging
Imports Spreadsheet = DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class ClosedXmlExcelDataOperations


        ' ClosedXML omits formula caches when evaluation on save is disabled.
        ' Write the caches it already holds without asking it to evaluate a formula.
        Private Sub WriteCachedFormulaResults(document As SpreadsheetDocument)
            Dim workbookPart = document.WorkbookPart
            For Each sheet In workbookPart.Workbook.Sheets.Elements(Of Spreadsheet.Sheet)()
                Dim worksheetPart = TryCast(workbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim worksheet As IXLWorksheet = Nothing
                If worksheetPart Is Nothing OrElse Not Workbook.TryGetWorksheet(sheet.Name.Value, worksheet) Then Continue For

                Dim cached = worksheet.CellsUsed().Where(Function(cell) cell.HasFormula AndAlso Not cell.CachedValue.IsBlank).
                    ToDictionary(Function(cell) cell.Address.ToStringRelative(), Function(cell) cell.CachedValue, StringComparer.OrdinalIgnoreCase)
                If cached.Count = 0 Then Continue For
                For Each entry In worksheetPart.Worksheet.Descendants(Of Spreadsheet.Cell)()
                    Dim value As XLCellValue
                    If cached.TryGetValue(entry.CellReference.Value, value) Then
                        WriteCachedFormulaValue(entry, value, Workbook.Use1904DateSystem)
                    End If
                Next
                worksheetPart.Worksheet.Save()
            Next
        End Sub

        Private Shared Function WorkbookSerialNumber(value As XLCellValue, use1904 As Boolean) As Double
            Dim serial = value.GetUnifiedNumber()
            Return If(use1904 AndAlso value.IsDateTime, serial - 1462, serial)
        End Function

        Private Shared Sub WriteCachedFormulaValue(cell As Spreadsheet.Cell, value As XLCellValue, use1904 As Boolean)
            Dim text As String
            Select Case value.Type
                Case XLDataType.Boolean
                    cell.DataType = Spreadsheet.CellValues.Boolean
                    text = If(value.GetBoolean(), "1", "0")
                Case XLDataType.Text
                    cell.DataType = Spreadsheet.CellValues.String
                    Try
                        text = XmlConvert.VerifyXmlChars(value.GetText())
                    Catch ex As XmlException
                        Throw New NotSupportedException("ClosedXML cannot round-trip a formula result containing characters that are invalid in XML.", ex)
                    End Try
                Case XLDataType.Error
                    cell.DataType = Spreadsheet.CellValues.Error
                    text = value.ToString(CultureInfo.InvariantCulture)
                Case Else
                    cell.DataType = Nothing
                    text = XmlConvert.ToString(WorkbookSerialNumber(value, use1904))
            End Select
            cell.CellValue = New Spreadsheet.CellValue(text)
        End Sub
    End Class

End Namespace
