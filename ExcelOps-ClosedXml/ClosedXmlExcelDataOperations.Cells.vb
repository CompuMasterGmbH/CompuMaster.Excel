Imports System.Globalization
Imports ClosedXML.Excel

Namespace ExcelOps

    Partial Public Class ClosedXmlExcelDataOperations

        Private Shared Sub ValidateAddress(cell As ExcelCell)
            If cell Is Nothing Then Throw New ArgumentNullException(NameOf(cell))
            If Not cell.ValidateFullCellAddressInclSheetName() Then Throw New InvalidCellAddressException(cell)
        End Sub

        Private Function Worksheet(sheetName As String) As IXLWorksheet
            If _chartSheetNames.Contains(sheetName, StringComparer.OrdinalIgnoreCase) Then Throw Unsupported("editing or reading chart sheets as worksheets")
            Return Workbook.Worksheet(sheetName)
        End Function

        Private Function CellAt(sheetName As String, rowIndex As Integer, columnIndex As Integer) As IXLCell
            ValidateCoordinates(rowIndex, columnIndex)
            Return Worksheet(sheetName).Cell(rowIndex + 1, columnIndex + 1)
        End Function

        Private Shared Sub ValidateCoordinates(rowIndex As Integer, columnIndex As Integer)
            If rowIndex < 0 OrElse rowIndex >= XLHelper.MaxRowNumber Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex))
            If columnIndex < 0 OrElse columnIndex >= XLHelper.MaxColumnNumber Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
        End Sub

        Private Shared Function CellObject(value As XLCellValue) As Object
            Select Case value.Type
                Case XLDataType.Blank
                    Return Nothing
                Case XLDataType.Boolean
                    Return value.GetBoolean()
                Case XLDataType.Number
                    Return value.GetNumber()
                Case XLDataType.Text
                    Return value.GetText()
                Case XLDataType.DateTime
                    Return value.GetDateTime()
                Case XLDataType.TimeSpan
                    Return value.GetTimeSpan()
                Case XLDataType.Error
                    Return value.ToString(CultureInfo.InvariantCulture)
                Case Else
                    Throw Unsupported("cell values of type " & value.Type.ToString())
            End Select
        End Function

        Private Shared Function ConvertValue(Of T)(value As XLCellValue) As T
            Dim boxed = CellObject(value)
            If boxed Is Nothing Then Return Nothing
            If TypeOf boxed Is T Then Return DirectCast(boxed, T)
            Dim targetType = If(Nullable.GetUnderlyingType(GetType(T)), GetType(T))
            If targetType Is GetType(DateTime) AndAlso value.IsNumber Then Return CType(CObj(DateTime.FromOADate(value.GetNumber())), T)
            If targetType Is GetType(TimeSpan) AndAlso value.IsNumber Then Return CType(CObj(TimeSpan.FromDays(value.GetNumber())), T)
            Try
                Return CType(Convert.ChangeType(boxed, targetType, CultureInfo.InvariantCulture), T)
            Catch ex As Exception When TypeOf ex Is InvalidCastException OrElse TypeOf ex Is OverflowException OrElse TypeOf ex Is FormatException
                Throw New FormatException("The cell value cannot be converted to " & targetType.Name & ".", ex)
            End Try
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(cell As ExcelCell) As T
            ValidateAddress(cell)
            Return ConvertValue(Of T)(CellAt(cell.SheetName, cell.RowIndex, cell.ColumnIndex).CachedValue)
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T
            Return ConvertValue(Of T)(CellAt(sheetName, rowIndex, columnIndex).CachedValue)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(cell As ExcelCell) As T?
            ValidateAddress(cell)
            Return TryLookupCellValue(Of T)(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T?
            Dim value = CellAt(sheetName, rowIndex, columnIndex).CachedValue
            If value.IsBlank OrElse (value.IsText AndAlso String.IsNullOrWhiteSpace(value.GetText())) Then Return Nothing
            Try
                Return ConvertValue(Of T)(value)
            Catch ex As FormatException
                Return Nothing
            End Try
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValueAsObject(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Object
            Return CellObject(CellAt(sheetName, rowIndex, columnIndex).CachedValue)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function HasMissingCachedFormulaResult(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            Return cell.HasFormula AndAlso cell.CachedValue.IsBlank
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(cell As ExcelCell) As String
            ValidateAddress(cell)
            Return LookupCellFormula(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            Return If(cell.HasFormula, cell.FormulaA1, Nothing)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(cell As ExcelCell) As Boolean
            ValidateAddress(cell)
            Return LookupCellIsLocked(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Return CellAt(sheetName, rowIndex, columnIndex).Style.Protection.Locked
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(cell As ExcelCell, value As T)
            ValidateAddress(cell)
            WriteCellValue(cell.SheetName, cell.RowIndex, cell.ColumnIndex, value)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer, value As T)
            Dim cell = WritableCell(sheetName, rowIndex, columnIndex)
            cell.Value = XLCellValue.FromObject(value, CultureInfo.InvariantCulture)
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String, immediatelyCalculateCellValue As Boolean)
            Dim cell = WritableCell(sheetName, rowIndex, columnIndex)
            If immediatelyCalculateCellValue Then EnsureCalculationEnabled()
            cell.Clear(XLClearOptions.Contents)
            cell.FormulaA1 = formula
            If immediatelyCalculateCellValue AndAlso cell.HasFormula Then
                RecalculateCell(sheetName, rowIndex, columnIndex, throwExceptionOnCalculationError:=True)
            End If
            AfterCellEdit()
        End Sub

        Private Function WritableCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As IXLCell
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            If cell.Worksheet.IsProtected AndAlso cell.Style.Protection.Locked Then
                Throw New WriteIntoLockedCellException(sheetName, rowIndex, columnIndex)
            End If
            Return cell
        End Function

        Private Sub AfterCellEdit()
            RecalculationRequired = True
            If LoadOptions.CalculateOnCellEdit AndAlso Not CalculationModuleDisabled Then RecalculateAll()
        End Sub

        Private Sub EnsureCalculationEnabled()
            If CalculationModuleDisabled Then Throw New FeatureDisabledException("Calculation engine")
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub RecalculateAllInternal()
            EnsureCalculationEnabled()
            Workbook.RecalculateAllFormulas()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RecalculateSheet(sheetName As String)
            EnsureCalculationEnabled()
            Worksheet(sheetName).RecalculateAllFormulas()
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>ClosedXML can also evaluate dirty dependencies elsewhere in the workbook.</remarks>
        Public Overrides Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, throwExceptionOnCalculationError As Boolean)
            EnsureCalculationEnabled()
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            If Not cell.HasFormula Then Return
            cell.InvalidateFormula()
            Dim result As XLCellValue
            Try
                result = cell.Value
            Catch ex As NotImplementedException
                Throw New FormulaComplexityNotSupportedException(ToAddress(cell), cell.FormulaA1, "ClosedXML could not evaluate this formula.", ex)
            End Try
            If throwExceptionOnCalculationError AndAlso result.IsError Then
                Throw New InvalidOperationException("Formula at " & ToAddress(cell).Address(True) & " returned " & result.ToString(CultureInfo.InvariantCulture))
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormattedText(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Return FormattedText(CellAt(sheetName, rowIndex, columnIndex))
        End Function

        Private Shared Function FormattedText(cell As IXLCell) As String
            Dim value = cell.CachedValue
            If Not (value.IsNumber OrElse value.IsDateTime OrElse value.IsTimeSpan) Then Return value.ToString(CultureInfo.CurrentCulture)
            Dim format = NumberFormat(cell)
            If String.IsNullOrEmpty(format) Then Return value.ToString(CultureInfo.CurrentCulture)
            Dim formatter As New ExcelNumberFormat.NumberFormat(format)
            Dim use1904 = cell.Worksheet.Workbook.Use1904DateSystem
            Return formatter.Format(WorkbookSerialNumber(value, use1904), CultureInfo.CurrentCulture, use1904)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormat(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Return NumberFormat(CellAt(sheetName, rowIndex, columnIndex))
        End Function

        Private Shared Function NumberFormat(cell As IXLCell) As String
            Dim style = cell.Style.NumberFormat
            If Not String.IsNullOrEmpty(style.Format) Then Return style.Format
            Return ExcelNumberFormats.BuiltInFormatCode(CUInt(Math.Max(0, style.NumberFormatId)))
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellErrorValue(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Dim value = CellAt(sheetName, rowIndex, columnIndex).CachedValue
            Return If(value.IsError, value.ToString(CultureInfo.InvariantCulture), Nothing)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function IsEmptyCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            Return Not cell.HasFormula AndAlso cell.CachedValue.IsBlank
        End Function

        Private Shared Function ToAddress(cell As IXLCell) As ExcelCell
            Return New ExcelCell(cell.Worksheet.Name, cell.Address.RowNumber - 1, cell.Address.ColumnNumber - 1, ExcelCell.ValueTypes.All)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupLastCell(sheetName As String) As ExcelCell
            Dim sheet = Worksheet(sheetName)
            Dim last = sheet.LastCellUsed(XLCellsUsedOptions.All)
            Return If(last Is Nothing, New ExcelCell(sheet.Name, 0, 0, ExcelCell.ValueTypes.All), ToAddress(last))
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupRowIndex(cell As ExcelCell) As Integer
            ValidateAddress(cell)
            Return cell.RowIndex
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupColumnIndex(cell As ExcelCell) As Integer
            ValidateAddress(cell)
            Return cell.ColumnIndex
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub ClearCells(overrideSheetName As String, rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)
            If rangeFirstCell Is Nothing Then Throw New ArgumentNullException(NameOf(rangeFirstCell))
            If rangeLastCell Is Nothing Then Throw New ArgumentNullException(NameOf(rangeLastCell))
            Dim sheetName = If(overrideSheetName, rangeFirstCell.SheetName)
            Dim area = WorksheetArea(sheetName, rangeFirstCell.RowIndex, rangeFirstCell.ColumnIndex, rangeLastCell.RowIndex, rangeLastCell.ColumnIndex)
            area.Clear(XLClearOptions.Contents)
            AfterCellEdit()
        End Sub

        Private Function WorksheetArea(sheetName As String, firstRow As Integer, firstColumn As Integer, lastRow As Integer, lastColumn As Integer) As IXLRange
            ValidateCoordinates(firstRow, firstColumn)
            ValidateCoordinates(lastRow, lastColumn)
            If lastRow < firstRow OrElse lastColumn < firstColumn Then Throw New ArgumentException("The range ends before it starts.")
            Return Worksheet(sheetName).Range(firstRow + 1, firstColumn + 1, lastRow + 1, lastColumn + 1)
        End Function
    End Class

End Namespace
