Imports System.IO
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Changes the visibility of one worksheet row.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="hidden">Whether to hide the row.</param>
        ''' <remarks>Retains the row's stored height, outline level, and style. Showing a row with an explicit zero height restores the worksheet's default height.</remarks>
        ''' <exception cref="NotSupportedException">Worksheet protection forbids formatting rows.</exception>
        Public Sub SetRowHidden(sheetName As String, rowIndex As Integer, hidden As Boolean)
            ValidateCoordinates(rowIndex, 0)
            Using LockWorkbookOperation()
                EnsureVisibilityChangeAllowed(sheetName, ExcelWorksheetAllowedActions.FormatRows)
                Dim part = GetWorksheetPart(sheetName)
                Dim data = GetSheetData(part)
                Dim row = FindRow(data, rowIndex, False)
                Dim defaultHidden = row Is Nothing AndAlso If(part.Worksheet.SheetFormatProperties?.ZeroHeight?.Value, False)
                Dim restoreHeight = Not hidden AndAlso If(row?.Height?.Value, -1) = 0
                If If(row?.Hidden?.Value, defaultHidden) = hidden AndAlso Not restoreHeight Then Return

                row = If(row, FindRow(data, rowIndex, True))
                row.Hidden = hidden
                If restoreHeight Then
                    row.Height = Nothing
                    row.CustomHeight = Nothing
                End If
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        ''' <summary>Changes the visibility of one worksheet column.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <param name="hidden">Whether to hide the column.</param>
        ''' <remarks>Retains the column's stored width, outline level, and style. Showing a column with an explicit zero width restores the worksheet's default width.</remarks>
        ''' <exception cref="NotSupportedException">Worksheet protection forbids formatting columns, or the worksheet contains multiple column layout groups.</exception>
        Public Sub SetColumnHidden(sheetName As String, columnIndex As Integer, hidden As Boolean)
            ValidateCoordinates(0, columnIndex)
            Using LockWorkbookOperation()
                EnsureVisibilityChangeAllowed(sheetName, ExcelWorksheetAllowedActions.FormatColumns)
                Dim part = GetWorksheetPart(sheetName)
                Dim layouts = part.Worksheet.Elements(Of Columns)().ToArray()
                If layouts.Length > 1 Then Throw UnsupportedOperation("Changing visibility in worksheets with multiple column layout groups")
                Dim layout = layouts.SingleOrDefault()
                Dim number = CUInt(columnIndex + 1)
                Dim nextColumn = FindColumnLayoutAtOrAfter(layout, number)
                Dim current = If(nextColumn IsNot Nothing AndAlso nextColumn.Min.Value <= number, nextColumn, Nothing)
                Dim restoreWidth = Not hidden AndAlso If(current?.Width?.Value, -1) = 0
                If If(current?.Hidden?.Value, False) = hidden AndAlso Not restoreWidth Then Return

                If layout Is Nothing Then
                    layout = New Columns()
                    part.Worksheet.AddChild(layout)
                End If
                If current Is Nothing Then
                    layout.InsertBefore(New Column With {.Min = number, .Max = number, .Hidden = hidden}, nextColumn)
                Else
                    Dim edited = SplitColumnLayout(layout, current, number)
                    edited.Hidden = hidden
                    If restoreWidth Then
                        edited.Width = Nothing
                        edited.CustomWidth = Nothing
                    End If
                End If
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        ''' <summary>Changes whether worksheet protection locks a cell.</summary>
        ''' <param name="cell">The worksheet cell to format.</param>
        ''' <param name="locked">Whether to lock the cell when the worksheet is protected.</param>
        ''' <remarks>Retains the cell's remaining formatting and its effective formula visibility setting.</remarks>
        ''' <exception cref="NotSupportedException">The worksheet is protected.</exception>
        Public Sub SetCellLocked(cell As ExcelCell, locked As Boolean)
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                If IsProtectedSheet(cell.SheetName) Then Throw UnsupportedOperation("Changing cell lock state on a protected worksheet")
                Dim sourceStyles = CurrentStyles
                Dim styleIndex = GetStoredStyleIndex(cell)
                Dim original = GetCellFormat(sourceStyles, styleIndex)
                Dim protection = EffectiveCellProtection(sourceStyles, original)
                If If(protection?.Locked?.Value, True) = locked Then Return

                Dim styles = If(DirectCast(sourceStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                InitializeCellFormats(styles)
                Dim template = If(original, GetCellFormat(styles, 0UI))
                Dim updated = DirectCast(template.CloneNode(True), CellFormat)
                Dim updatedProtection = If(DirectCast(protection?.CloneNode(True), Protection), New Protection())
                updatedProtection.Locked = locked
                updated.ApplyProtection = True
                updated.Protection = updatedProtection
                Dim index = WorksheetStyleTransfer.AppendStyleRecord(styles.CellFormats, updated)
                SetStoredCellStyle(New ExcelRange(cell), styles, index)
            End Using
        End Sub

        Private Sub EnsureVisibilityChangeAllowed(sheetName As String, action As ExcelWorksheetAllowedActions)
            Dim allowed = GetWorksheetAllowedActions(sheetName)
            If allowed.HasValue AndAlso Not allowed.Value.HasFlag(action) Then
                Throw UnsupportedOperation("Changing visibility on a worksheet that forbids formatting the selected axis")
            End If
        End Sub

        Private Shared Function FindColumnLayoutAtOrAfter(layout As Columns, columnNumber As UInteger) As Column
            If layout Is Nothing Then Return Nothing
            Dim previousEnd As UInteger = 0UI
            Dim result As Column = Nothing
            For Each element In layout.ChildElements
                Dim column = TryCast(element, Column)
                Dim first = column?.Min?.Value
                Dim last = column?.Max?.Value
                If Not first.HasValue OrElse Not last.HasValue OrElse first.Value <= previousEnd OrElse
                    last.Value < first.Value OrElse last.Value > ColumnCount Then
                    Throw New InvalidDataException("The worksheet contains invalid or overlapping column layout ranges.")
                End If
                If result Is Nothing AndAlso last.Value >= columnNumber Then result = column
                previousEnd = last.Value
            Next
            Return result
        End Function

        Private Shared Function SplitColumnLayout(layout As Columns, original As Column, columnNumber As UInteger) As Column
            If original.Min.Value = original.Max.Value Then Return original
            If original.Min.Value < columnNumber Then
                Dim previous = DirectCast(original.CloneNode(False), Column)
                previous.Max = columnNumber - 1UI
                layout.InsertBefore(previous, original)
            End If
            Dim edited = DirectCast(original.CloneNode(False), Column)
            edited.Min = columnNumber
            edited.Max = columnNumber
            layout.InsertBefore(edited, original)
            If columnNumber < original.Max.Value Then
                Dim following = DirectCast(original.CloneNode(False), Column)
                following.Min = columnNumber + 1UI
                layout.InsertBefore(following, original)
            End If
            original.Remove()
            Return edited
        End Function

        Private Shared Function EffectiveCellProtection(styles As Stylesheet, format As CellFormat) As Protection
            If format Is Nothing Then Return Nothing
            If format.Protection IsNot Nothing AndAlso If(format.ApplyProtection?.Value, True) Then Return format.Protection
            Return styles?.CellStyleFormats?.Elements(Of CellFormat)().ElementAtOrDefault(CInt(If(format.FormatId?.Value, 0UI)))?.Protection
        End Function

    End Class

End Namespace
