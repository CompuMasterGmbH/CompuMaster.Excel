Imports System.Xml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists the names of the workbook's stored cell styles.</summary>
        ''' <returns>Style names in workbook order.</returns>
        Public Function GetNamedCellStyles() As IReadOnlyList(Of String)
            Using LockWorkbookOperation()
                Dim entries = CurrentStyles?.CellStyles?.Elements(Of CellStyle)()
                Return Array.AsReadOnly(If(entries?.Select(Function(item) item.Name.Value).ToArray(), Array.Empty(Of String)()))
            End Using
        End Function

        ''' <summary>Reads the named style associated with the cell's stored style.</summary>
        ''' <param name="cell">Cell to inspect, including a cell with no stored value.</param>
        ''' <returns>A name, or null when the workbook has no named style for the cell.</returns>
        Public Function GetCellStyleName(cell As ExcelCell) As String
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim styles = CurrentStyles
                Dim id = If(GetCellFormat(styles, GetStoredStyleIndex(cell))?.FormatId?.Value, 0UI)
                Return styles?.CellStyles?.Elements(Of CellStyle)().FirstOrDefault(Function(item) If(item.FormatId?.Value, UInteger.MaxValue) = id)?.Name?.Value
            End Using
        End Function

        ''' <summary>Adds a named style based on the stored style of a worksheet cell.</summary>
        ''' <param name="name">Name of the new style.</param>
        ''' <param name="source">Cell whose stored base formatting defines the style.</param>
        ''' <exception cref="ArgumentException">A style with this name already exists.</exception>
        Public Sub AddNamedCellStyle(name As String, source As ExcelCell)
            ValidateCellStyleName(name)
            ValidateAddress(source)
            ValidateCoordinates(source.RowIndex, source.ColumnIndex)
            Using LockWorkbookOperation()
                Dim styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                InitializeCellFormats(styles)
                If FindNamedCellStyle(styles, name) IsNot Nothing Then Throw New ArgumentException("The workbook already has that style.", NameOf(name))
                If styles.CellStyles Is Nothing Then
                    styles.CellStyles = New CellStyles(New CellStyle With {.Name = "Normal", .FormatId = 0UI, .BuiltinId = 0UI}) With {.Count = 1UI}
                    If FindNamedCellStyle(styles, name) IsNot Nothing Then Throw New ArgumentException("The workbook already has that style.", NameOf(name))
                End If
                Dim current = If(GetCellFormat(styles, GetStoredStyleIndex(source)), GetCellFormat(styles, 0UI))
                Dim inheritedId = If(current.FormatId?.Value, 0UI)
                Dim inherited = styles.CellStyleFormats.Elements(Of CellFormat)().ElementAtOrDefault(CInt(inheritedId))
                Dim format = DirectCast(current.CloneNode(True), CellFormat)
                format.FormatId = Nothing
                format.FontId = CUInt(StyleComponentId(current.ApplyFont?.Value, current.FontId?.Value, inherited?.FontId?.Value))
                format.FillId = CUInt(StyleComponentId(current.ApplyFill?.Value, current.FillId?.Value, inherited?.FillId?.Value))
                format.BorderId = CUInt(StyleComponentId(current.ApplyBorder?.Value, current.BorderId?.Value, inherited?.BorderId?.Value))
                format.NumberFormatId = If(If(current.ApplyNumberFormat?.Value, True), If(current.NumberFormatId?.Value, If(inherited?.NumberFormatId?.Value, 0UI)),
                    If(inherited?.NumberFormatId?.Value, 0UI))
                If Not If(current.ApplyAlignment?.Value, True) OrElse format.Alignment Is Nothing Then
                    format.Alignment = DirectCast(inherited?.Alignment?.CloneNode(True), Alignment)
                End If
                If Not If(current.ApplyProtection?.Value, True) OrElse format.Protection Is Nothing Then
                    format.Protection = DirectCast(inherited?.Protection?.CloneNode(True), Protection)
                End If
                Dim id = WorksheetStyleTransfer.AppendStyleRecord(styles.CellStyleFormats, format)
                styles.CellStyles.AppendChild(New CellStyle With {.Name = name, .FormatId = id})
                styles.CellStyles.Count = CUInt(styles.CellStyles.ChildElements.Count)
                _editedStyles = styles
            End Using
        End Sub

        ''' <summary>Applies an existing named style to a rectangular range.</summary>
        ''' <param name="range">Destination cells.</param>
        ''' <param name="name">An existing workbook style name.</param>
        ''' <remarks>Retains the values and formulas in the range.</remarks>
        Public Sub ApplyNamedCellStyle(range As ExcelRange, name As String)
            ValidateFormattingRange(range)
            ValidateCellStyleName(name)
            Using LockWorkbookOperation()
                Dim styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                Dim record = FindNamedCellStyle(styles, name)
                If record?.FormatId Is Nothing Then Throw New ArgumentException("The workbook has no such named style.", NameOf(name))
                Dim baseFormat = styles.CellStyleFormats.Elements(Of CellFormat)().ElementAt(CInt(record.FormatId.Value))
                Dim format = DirectCast(baseFormat.CloneNode(True), CellFormat)
                format.FormatId = record.FormatId.Value
                format.ApplyFont = True
                format.ApplyFill = True
                format.ApplyBorder = True
                format.ApplyNumberFormat = True
                If format.Alignment IsNot Nothing Then format.ApplyAlignment = True
                If format.Protection IsNot Nothing Then format.ApplyProtection = True
                Dim index = WorksheetStyleTransfer.AppendStyleRecord(styles.CellFormats, format)
                SetStoredCellStyle(range, styles, index)
            End Using
        End Sub

        ''' <summary>Renames a custom workbook cell style.</summary>
        ''' <param name="name">Current custom style name.</param>
        ''' <param name="newName">New style name.</param>
        Public Sub RenameNamedCellStyle(name As String, newName As String)
            ValidateCellStyleName(name)
            ValidateCellStyleName(newName)
            Using LockWorkbookOperation()
                Dim styles = DirectCast(CurrentStyles?.CloneNode(True), Stylesheet)
                Dim record = FindNamedCellStyle(styles, name)
                If record Is Nothing OrElse record.BuiltinId IsNot Nothing Then Throw New ArgumentException("Expected a custom style.", NameOf(name))
                Dim duplicate = FindNamedCellStyle(styles, newName)
                If duplicate IsNot Nothing AndAlso duplicate IsNot record Then Throw New ArgumentException("The workbook already has that style.", NameOf(newName))
                record.Name = newName
                _editedStyles = styles
            End Using
        End Sub

        ''' <summary>Removes the name of a custom cell style and preserves existing cell formatting.</summary>
        ''' <param name="name">Custom style name.</param>
        ''' <returns>True when the name was removed.</returns>
        Public Function RemoveNamedCellStyle(name As String) As Boolean
            ValidateCellStyleName(name)
            Using LockWorkbookOperation()
                Dim styles = DirectCast(CurrentStyles?.CloneNode(True), Stylesheet)
                Dim record = FindNamedCellStyle(styles, name)
                If record Is Nothing Then Return False
                If record.BuiltinId IsNot Nothing Then Throw New ArgumentException("Expected a custom style.", NameOf(name))
                record.Remove()
                styles.CellStyles.Count = CUInt(styles.CellStyles.ChildElements.Count)
                _editedStyles = styles
                Return True
            End Using
        End Function

        Private Shared Function FindNamedCellStyle(styles As Stylesheet, name As String) As CellStyle
            Return styles?.CellStyles?.Elements(Of CellStyle)().FirstOrDefault(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Sub ValidateCellStyleName(name As String)
            If String.IsNullOrWhiteSpace(name) OrElse name.Length > 255 Then Throw New ArgumentException("Expected a cell style name.", NameOf(name))
            XmlConvert.VerifyXmlChars(name)
        End Sub

        Private Sub SetStoredCellStyle(range As ExcelRange, styles As Stylesheet, index As UInteger)
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim part = GetWorksheetPart(first.SheetName)
            Dim data = GetSheetData(part)
            For rowIndex = first.RowIndex To last.RowIndex
                Dim row = FindRow(data, rowIndex, True)
                For columnIndex = first.ColumnIndex To last.ColumnIndex
                    FindCell(row, rowIndex, columnIndex, True).StyleIndex = index
                Next
            Next
            UpdateDimension(part.Worksheet, first.SheetName, first.RowIndex, first.ColumnIndex)
            UpdateDimension(part.Worksheet, first.SheetName, last.RowIndex, last.ColumnIndex)
            _editedStyles = styles
            _changedSheets.Add(part)
        End Sub

    End Class

End Namespace
