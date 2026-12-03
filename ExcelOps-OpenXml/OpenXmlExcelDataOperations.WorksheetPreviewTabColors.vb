Imports System.Collections.ObjectModel
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the display colors of the visible worksheet tabs.</summary>
        ''' <returns>A dictionary keyed by worksheet name. Worksheets without an explicit display color, hidden worksheets, and chart sheets are omitted.</returns>
        ''' <remarks>Workbook design colors and Excel tint adjustments are resolved to RGB.</remarks>
        Public Function GetWorksheetPreviewTabColors() As IReadOnlyDictionary(Of String, Color)
            Using LockWorkbookOperation()
                Dim result As New Dictionary(Of String, Color)(StringComparer.OrdinalIgnoreCase)
                Dim palette As String() = Nothing
                For Each sheet In WorkbookSheets()
                    If Not IsVisible(sheet) Then Continue For
                    Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                    If part Is Nothing Then Continue For
                    Dim stored = ReadPreviewTabColor(part)
                    If stored Is Nothing Then Continue For
                    If palette Is Nothing Then palette = GetThemePalette()
                    Dim color = ResolvePreviewColor(ReadStyleColor(stored), palette)
                    If color.HasValue Then result.Add(sheet.Name.Value, color.Value)
                Next
                Return New ReadOnlyDictionary(Of String, Color)(result)
            End Using
        End Function

        Private Shared Function ReadPreviewTabColor(part As WorksheetPart) As TabColor
            If part.IsRootElementLoaded Then Return part.Worksheet.SheetProperties?.TabColor

            ' Sheet properties precede the worksheet data. Avoid loading the sheet solely for its tab color.
            Using reader = OpenXmlReader.Create(part)
                If reader.Read() AndAlso reader.IsStartElement AndAlso reader.ElementType Is GetType(Worksheet) AndAlso
                    reader.ReadFirstChild() AndAlso reader.IsStartElement AndAlso reader.ElementType Is GetType(SheetProperties) Then
                    Return DirectCast(reader.LoadCurrentElement(), SheetProperties).TabColor
                End If
            End Using
            Return Nothing
        End Function

    End Class

End Namespace
