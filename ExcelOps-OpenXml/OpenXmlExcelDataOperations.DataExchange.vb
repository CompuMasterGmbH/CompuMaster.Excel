Imports System.IO
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Writes a copy of the workbook package to a writable stream.</summary>
        ''' <param name="destination">The stream receives the completed package at its current position and remains open.</param>
        ''' <param name="cachedCalculationsOption">Controls whether the copy retains stored formula results.</param>
        ''' <param name="recalculateWorkbook">True to recalculate the copy, false to skip calculation, or null for the default save behavior.</param>
        ''' <remarks>Preserves the current Open XML format and configured file encryption. Workbook serialization completes before the caller's stream is written.</remarks>
        Public Sub SaveCopyTo(destination As Stream, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines,
                              Optional recalculateWorkbook As Boolean? = Nothing)
            If destination Is Nothing Then Throw New ArgumentNullException(NameOf(destination))
            If Not destination.CanWrite Then Throw New ArgumentException("Expected a writable output stream.", NameOf(destination))
            Using snapshot As New MemoryStream()
                Using LockWorkbookOperation()
                    EnsureVisibleSheetForSave()
                    If recalculateWorkbook.GetValueOrDefault(RecalculationRequired AndAlso Not CalculationModuleDisabled) Then
                        Using copy = Clone()
                            RecalculateWorkbookCopy(copy)
                            copy.WriteWorkbookCopy(snapshot, cachedCalculationsOption)
                        End Using
                    Else
                        WriteWorkbookCopy(snapshot, cachedCalculationsOption)
                    End If
                End Using
                snapshot.WriteTo(destination)
            End Using
        End Sub

        ''' <summary>Reads a rectangular matrix of cell values in worksheet order.</summary>
        ''' <param name="range">Worksheet and range to read.</param>
        ''' <param name="calculationMode">Specifies how to handle formulas with missing results.</param>
        ''' <returns>A zero-based array indexed by row and column, with null for empty cells.</returns>
        Public Function ReadRangeValues(range As ExcelRange, calculationMode As FormulaCalculationMode) As Object(,)
            ValidateFormattingRange(range)
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim result(last.RowIndex - first.RowIndex, last.ColumnIndex - first.ColumnIndex) As Object
            Using LockWorkbookOperation()
                For row = first.RowIndex To last.RowIndex
                    For column = first.ColumnIndex To last.ColumnIndex
                        result(row - first.RowIndex, column - first.ColumnIndex) = LookupCellValueAsObject(first.SheetName, row, column, calculationMode)
                    Next
                Next
            End Using
            Return result
        End Function

        Private Sub WriteWorkbookCopy(destination As Stream, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption)
            Dim reset = cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation OrElse
                (cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired AndAlso RecalculationRequired)
            WriteWorkbookOutput(destination, reset, _currentDocumentType, _fileEncryption)
        End Sub

        ''' <summary>Writes a rectangular matrix of values beginning at a worksheet cell.</summary>
        ''' <param name="start">The upper-left cell of the destination.</param>
        ''' <param name="values">A zero-based two-dimensional array. Null elements clear cell values.</param>
        ''' <remarks>Validates the values and destination before writing, retains existing styles and calculates after the last edit when automatic calculation is enabled.
        ''' Grouped multi-cell formulas and shared formulas must be handled through the workbook's individual edit operations.</remarks>
        Public Sub WriteRangeValues(start As ExcelCell, values As Object(,))
            ValidateAddress(start)
            ValidateCoordinates(start.RowIndex, start.ColumnIndex)
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            If values.GetLowerBound(0) <> 0 OrElse values.GetLowerBound(1) <> 0 Then
                Throw New ArgumentException("Expected a zero-based value matrix.", NameOf(values))
            End If
            If values.Length = 0 Then Return
            ValidateCoordinates(start.RowIndex + values.GetUpperBound(0), start.ColumnIndex + values.GetUpperBound(1))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(start.SheetName)
                Dim sheetName = start.SheetName
                Dim pending As New List(Of (Row As Integer, Column As Integer, Payload As Cell, NumberFormat As String))(values.Length)
                For rowOffset = 0 To values.GetUpperBound(0)
                    Dim rowIndex = start.RowIndex + rowOffset
                    Dim row = FindRow(GetSheetData(part), rowIndex, False)
                    For columnOffset = 0 To values.GetUpperBound(1)
                        Dim columnIndex = start.ColumnIndex + columnOffset
                        Dim cell = FindCell(row, rowIndex, columnIndex, False)
                        If Not IsEditableSingleCellArray(cell, sheetName, rowIndex, columnIndex) AndAlso
                            IsGroupedFormulaCell(part, sheetName, rowIndex, columnIndex, cell?.CellFormula) Then
                            Throw UnsupportedOperation("Writing a matrix over grouped or shared formulas")
                        End If
                        Dim item = PrepareCellValue(sheetName, rowIndex, columnIndex, values(rowOffset, columnOffset))
                        pending.Add((rowIndex, columnIndex, item.Payload, item.NumberFormat))
                    Next
                Next
                For Each item In pending
                    EditCell(sheetName, item.Row, item.Column, item.Payload, calculateOnEdit:=False, numberFormat:=item.NumberFormat)
                Next
                If _pendingCellEdits.Count > 0 Then
                    Dim calculation As New FormulaCalculation(Me)
                    calculation.RecalculateAfterEdit()
                End If
            End Using
        End Sub

    End Class

End Namespace
