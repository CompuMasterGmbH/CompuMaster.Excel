Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly EscapedText As New Regex("_x([0-9a-f]{4})_", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
        Private Shared ReadOnly TextToEscape As New Regex(
            "_(?=[xX][0-9A-Fa-f]{4}_)|[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]")
        Private ReadOnly _formulaRanges As New Dictionary(Of (Part As WorksheetPart, IncludeShared As Boolean), List(Of ExcelRange))

        Private Shared Sub ValidateCoordinates(rowIndex As Integer, columnIndex As Integer)
            If rowIndex < 0 OrElse rowIndex >= 1048576 Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex))
            If columnIndex < 0 OrElse columnIndex >= 16384 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
        End Sub

        Private Shared Sub ValidateAddress(cell As ExcelCell)
            If cell Is Nothing Then Throw New ArgumentNullException(NameOf(cell))
            If Not cell.ValidateFullCellAddressInclSheetName() Then Throw New InvalidCellAddressException(cell)
        End Sub

        Private Shared Function FindRow(data As SheetData, rowIndex As Integer, create As Boolean) As Row
            Dim rowNumber = CUInt(rowIndex + 1)
            Dim currentNumber As UInteger
            Dim nextRow As Row = Nothing
            For Each row In data.Elements(Of Row)()
                currentNumber = If(row.RowIndex?.Value, currentNumber + 1UI)
                If currentNumber = rowNumber Then Return row
                If currentNumber > rowNumber Then
                    nextRow = row
                    Exit For
                End If
            Next
            If Not create Then Return Nothing
            Return data.InsertBefore(New Row With {.RowIndex = rowNumber}, nextRow)
        End Function

        Private Shared Function FindCell(row As Row, rowIndex As Integer, columnIndex As Integer, create As Boolean) As Cell
            If row Is Nothing Then Return Nothing
            Dim currentIndex = -1
            Dim nextCell As Cell = Nothing
            For Each cell In row.Elements(Of Cell)()
                currentIndex = WorksheetCellColumn(cell, currentIndex)
                If currentIndex = columnIndex Then Return cell
                If currentIndex > columnIndex Then
                    nextCell = cell
                    Exit For
                End If
            Next
            If Not create Then Return Nothing
            Dim result As New Cell With {.CellReference = ExcelCell.LocalCellAddress(rowIndex, columnIndex)}
            If nextCell Is Nothing Then
                Return row.InsertBefore(result, row.GetFirstChild(Of ExtensionList)())
            End If
            Return row.InsertBefore(result, nextCell)
        End Function

        Private Shared Function WorksheetCellColumn(cell As Cell, previousColumn As Integer) As Integer
            Return If(cell.CellReference Is Nothing, previousColumn + 1,
                      New ExcelCell(Nothing, cell.CellReference.Value, ExcelCell.ValueTypes.All).ColumnIndex)
        End Function

        Private Function GetCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Cell
            ValidateCoordinates(rowIndex, columnIndex)
            Dim data = GetSheetData(GetWorksheetPart(sheetName))
            Return FindCell(FindRow(data, rowIndex, False), rowIndex, columnIndex, False)
        End Function

        Private Shared Function GetSheetData(part As WorksheetPart) As SheetData
            Dim data = part.Worksheet.GetFirstChild(Of SheetData)()
            If data Is Nothing Then Throw New IO.InvalidDataException("The worksheet is missing its sheet data.")
            Return data
        End Function

        Private Sub EditCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, payload As Cell,
                             Optional calculateOnEdit As Boolean = True, Optional replaceSpillAnchor As Boolean = False,
                             Optional numberFormat As String = Nothing)
            ValidateCoordinates(rowIndex, columnIndex)
            Dim part = GetWorksheetPart(sheetName)
            Dim data = GetSheetData(part)
            Dim row = FindRow(data, rowIndex, False)
            Dim existing = FindCell(row, rowIndex, columnIndex, False)
            If existing Is Nothing AndAlso Not payload.HasChildren Then Return
            Dim singleArray = IsEditableSingleCellArray(existing, sheetName, rowIndex, columnIndex)
            If Not replaceSpillAnchor AndAlso Not singleArray AndAlso
                IsGroupedFormulaCell(part, sheetName, rowIndex, columnIndex, existing?.CellFormula, includeShared:=False) Then
                Throw UnsupportedOperation("Editing cells in array or data-table formula ranges")
            End If
            ExpandSharedFormulaForCellEdit(part, sheetName, existing?.CellFormula)
            If singleArray Then InvalidateGroupedFormulaRanges(part)
            Dim target = existing
            If target Is Nothing Then
                row = If(row, FindRow(data, rowIndex, True))
                target = FindCell(row, rowIndex, columnIndex, True)
                UpdateDimension(part.Worksheet, sheetName, rowIndex, columnIndex)
            End If
            _calculationChainInvalid = _calculationChainInvalid OrElse target.CellFormula IsNot Nothing OrElse payload.CellFormula IsNot Nothing
            target.CellFormula = Nothing
            target.CellValue = Nothing
            target.InlineString = Nothing
            For Each child In payload.ChildElements.ToList()
                child.Remove()
                target.AddChild(child)
            Next
            target.DataType = payload.DataType
            target.ValueMetaIndex = payload.ValueMetaIndex
            If payload.CellMetaIndex IsNot Nothing Then
                target.CellMetaIndex = payload.CellMetaIndex
                InvalidateGroupedFormulaRanges(part)
            End If
            _changedSheets.Add(part)
            RecalculationRequired = True
            If numberFormat IsNot Nothing Then
                Dim address As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                ApplyCellFormatting(New ExcelRange(address, address), New ExcelCellFormatting With {.NumberFormat = numberFormat})
            End If
            RecordCellEdit(sheetName, rowIndex, columnIndex, calculateOnEdit)
        End Sub

        Private Shared Function IsEditableSingleCellArray(cell As Cell, sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Dim formula = cell?.CellFormula
            If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Array OrElse
                cell.CellMetaIndex IsNot Nothing OrElse cell.ValueMetaIndex IsNot Nothing OrElse
                String.IsNullOrEmpty(formula.Reference?.Value) Then Return False
            Dim range As New ExcelRange(sheetName, formula.Reference.Value)
            Return range.AddressStart.RowIndex = rowIndex AndAlso range.AddressEnd.RowIndex = rowIndex AndAlso
                range.AddressStart.ColumnIndex = columnIndex AndAlso range.AddressEnd.ColumnIndex = columnIndex
        End Function

        Private Function IsGroupedFormulaCell(part As WorksheetPart, sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                             formula As CellFormula, Optional includeShared As Boolean = True) As Boolean
            Dim kind = If(formula?.FormulaType?.Value, CellFormulaValues.Normal)
            If kind <> CellFormulaValues.Normal AndAlso (includeShared OrElse kind <> CellFormulaValues.Shared) Then Return True
            For Each range In GroupedFormulaRanges(part, sheetName, includeShared)
                If CellIsInRange(rowIndex, columnIndex, range) Then Return True
            Next
            Return False
        End Function

        Private Function GroupedFormulaRanges(part As WorksheetPart, sheetName As String, includeShared As Boolean) As List(Of ExcelRange)
            Dim ranges As List(Of ExcelRange) = Nothing
            If Not _formulaRanges.TryGetValue((part, includeShared), ranges) Then
                ranges = GetSheetData(part).Descendants(Of CellFormula)().
                    Where(Function(item) item.Reference IsNot Nothing AndAlso item.FormulaType IsNot Nothing AndAlso
                        item.FormulaType.Value <> CellFormulaValues.Normal AndAlso (includeShared OrElse item.FormulaType.Value <> CellFormulaValues.Shared)).
                    Select(Function(item) New ExcelRange(sheetName, item.Reference.Value)).
                    Where(Function(range) range.AddressStart.RowIndex <> range.AddressEnd.RowIndex OrElse
                        range.AddressStart.ColumnIndex <> range.AddressEnd.ColumnIndex).ToList()
                _formulaRanges.Add((part, includeShared), ranges)
            End If
            Return ranges
        End Function

        Private Sub InvalidateGroupedFormulaRanges(part As WorksheetPart)
            _formulaRanges.Remove((part, True))
            _formulaRanges.Remove((part, False))
            Dim data = part.Worksheet.GetFirstChild(Of SheetData)()
            If data IsNot Nothing Then _sharedFormulaIndexes.Remove(data)
        End Sub

        Private Shared Sub UpdateDimension(worksheet As Worksheet, sheetName As String, rowIndex As Integer, columnIndex As Integer)
            Dim dimension = worksheet.SheetDimension
            If dimension?.Reference Is Nothing Then Return
            Dim oldBounds As New ExcelRange(sheetName, dimension.Reference.Value)
            Dim first = ExcelCell.LocalCellAddress(System.Math.Min(rowIndex, oldBounds.AddressStart.RowIndex), System.Math.Min(columnIndex, oldBounds.AddressStart.ColumnIndex))
            Dim last = ExcelCell.LocalCellAddress(System.Math.Max(rowIndex, oldBounds.AddressEnd.RowIndex), System.Math.Max(columnIndex, oldBounds.AddressEnd.ColumnIndex))
            If first <> oldBounds.AddressStart.Address OrElse last <> oldBounds.AddressEnd.Address Then
                dimension.Reference = first & ":" & last
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function HasMissingCachedFormulaResult(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Using LockWorkbookOperation()
                Dim cell = GetCell(sheetName, rowIndex, columnIndex)
                If cell?.CellFormula IsNot Nothing Then Return IsMissingFormulaResult(cell)
                If cell?.CellValue IsNot Nothing OrElse cell?.InlineString IsNot Nothing Then Return False
                Dim part = GetWorksheetPart(sheetName)
                If Not IsGroupedFormulaCell(part, sheetName, rowIndex, columnIndex, Nothing, includeShared:=False) Then Return False
                Dim cells = GetSheetData(part).Descendants(Of Cell)()
                Return ReadCalculatedArrayRanges(FormulaCellMetadata, cells).Any(Function(spill) spill.Contains(rowIndex, columnIndex))
            End Using
        End Function

        Private Shared Function IsMissingFormulaResult(cell As Cell) As Boolean
            If cell?.CellFormula Is Nothing Then Return False
            Dim value = cell.CellValue?.Text
            Return value Is Nothing OrElse (value.Length = 0 AndAlso If(cell.DataType?.Value, CellValues.Number) <> CellValues.String)
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValueAsObject(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Object
            Return ReadApiCellValue(sheetName, rowIndex, columnIndex, GetType(Object))
        End Function

        Private Function ReadApiCellValue(sheetName As String, rowIndex As Integer, columnIndex As Integer, targetType As Type) As Object
            Using LockWorkbookOperation()
                Dim value = ReadCellValue(sheetName, rowIndex, columnIndex, GetCell(sheetName, rowIndex, columnIndex))
                If TypeOf value Is String Then
                    Dim text = DirectCast(value, String)
                    If text.Length > 0 AndAlso Trim(text) = Nothing Then Return Nothing
                End If
                If Not TypeOf value Is Double OrElse (targetType IsNot GetType(Object) AndAlso targetType IsNot GetType(DateTime)) Then Return value

                If Not IsCalendarNumberFormat(LookupCellFormat(sheetName, rowIndex, columnIndex)) Then Return value

                ' Excel exposes dates as OLE Automation values. Time-only fractions keep the OLE epoch in either date system.
                Dim serial = DirectCast(value, Double)
                If System.Math.Abs(serial) >= 1 AndAlso If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False) Then serial += 1462
                If serial > -657435.0 AndAlso serial < 2958466.0 Then Return DateTime.FromOADate(serial)
                Return value
            End Using
        End Function


        Private Shared Function IsCalendarNumberFormat(format As String) As Boolean
            If Not New ExcelNumberFormat.NumberFormat(format).IsDateTimeFormat Then Return False
            Dim tokens = Regex.Replace(format, """(?:[^""]|"""")*""|\\.|_.|\*.|\[[^\]]*\]|AM/PM|A/P", String.Empty, RegexOptions.IgnoreCase)
                If Not Regex.IsMatch(tokens, "[yd]|m{3}", RegexOptions.IgnoreCase) AndAlso
                    (Not Regex.IsMatch(tokens, "m", RegexOptions.IgnoreCase) OrElse Regex.IsMatch(tokens, "[hs]", RegexOptions.IgnoreCase)) Then Return False
            Return True
        End Function

        Private Function ReadCellValue(sheetName As String, rowIndex As Integer, columnIndex As Integer, cell As Cell,
                                       Optional sharedStrings As SharedStringItem() = Nothing) As Object
            If cell Is Nothing Then Return Nothing
            Dim value = cell.CellValue?.Text
            Dim dataType = If(cell.DataType?.Value, CellValues.Number)
            If IsMissingFormulaResult(cell) Then
                Throw New MissingCalculatedCellValueException(FilePath, sheetName, rowIndex, columnIndex, cell.CellFormula.Text)
            End If
            If dataType = CellValues.InlineString Then Return DecodeText(cell.InlineString)
            If value Is Nothing Then Return Nothing
            If dataType = CellValues.SharedString Then
                Dim stringIndex = Integer.Parse(value, CultureInfo.InvariantCulture)
                Dim item = If(sharedStrings Is Nothing,
                    WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ElementAtOrDefault(stringIndex),
                    sharedStrings.ElementAtOrDefault(stringIndex))
                If item Is Nothing Then Throw New FormatException("The cell refers to a missing shared string.")
                Return DecodeText(item)
            End If
            If dataType = CellValues.Boolean Then Return Xml.XmlConvert.ToBoolean(value)
            If dataType = CellValues.Number Then Return If(value.Length = 0, Nothing, CType(Double.Parse(value, NumberStyles.Float, CultureInfo.InvariantCulture), Object))
            If dataType = CellValues.Date Then Return Xml.XmlConvert.ToDateTime(value, Xml.XmlDateTimeSerializationMode.RoundtripKind)
            If dataType = CellValues.Error Then Return ReadStoredFormulaError(cell)
            Return DecodeText(value)
        End Function

        Private Shared Function DecodeText(container As OpenXmlCompositeElement) As String
            If container Is Nothing Then Return Nothing
            ' Phonetic annotations are separate from the displayed value.
            Return DecodeText(String.Concat(container.ChildElements.Select(
                Function(child) If(TypeOf child Is Text OrElse TypeOf child Is Run, child.InnerText, Nothing))))
        End Function

        Private Shared Function EncodeText(value As String) As String
            Return TextToEscape.Replace(value, Function(m) "_x" & (AscW(m.Value(0)) And &HFFFF).ToString("X4", CultureInfo.InvariantCulture) & "_")
        End Function

        Private Shared Function DecodeText(value As String) As String
            Return EscapedText.Replace(value, Function(m) ChrW(Integer.Parse(m.Groups(1).Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString())
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(cell As ExcelCell) As T
            ValidateAddress(cell)
            Return ReadLegacyCellValue(Of T)(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc/>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T
            Dim value = ReadApiCellValue(sheetName, rowIndex, columnIndex, If(Nullable.GetUnderlyingType(GetType(T)), GetType(T)))
            Return ConvertValue(Of T)(value)
        End Function

        Private Shared Function ConvertValue(Of T)(value As Object) As T
            If value Is Nothing Then Return Nothing
            If TypeOf value Is T Then Return DirectCast(value, T)
            Dim targetType = If(Nullable.GetUnderlyingType(GetType(T)), GetType(T))
            Try
                Return CType(Convert.ChangeType(value, targetType, CultureInfo.InvariantCulture), T)
            Catch ex As Exception When TypeOf ex Is InvalidCastException OrElse TypeOf ex Is OverflowException OrElse TypeOf ex Is FormatException
                Throw New FormatException("The cell value cannot be converted to " & targetType.Name & ".", ex)
            End Try
        End Function

        ''' <inheritdoc/>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(cell As ExcelCell) As T?
            ValidateAddress(cell)
            Return TryLookupCellValue(Of T)(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T?
            Dim value = ReadApiCellValue(sheetName, rowIndex, columnIndex, If(Nullable.GetUnderlyingType(GetType(T)), GetType(T)))
            If value Is Nothing OrElse (TypeOf value Is String AndAlso String.IsNullOrWhiteSpace(DirectCast(value, String))) Then Return Nothing
            Try
                Return ConvertValue(Of T)(value)
            Catch ex As FormatException
                Return Nothing
            End Try
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(cell As ExcelCell) As String
            Using LockWorkbookOperation()
                ValidateAddress(cell)
                Return LookupCellFormula(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
            End Using
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Shared-formula followers return the anchor formula translated to the requested cell. Use <see cref="LookupStoredCellFormula"/> to read the stored XLSX text.</remarks>
        Public Overrides Function LookupCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Using LockWorkbookOperation()
                Dim cell = GetCell(sheetName, rowIndex, columnIndex)
                Dim formula = cell?.CellFormula
                If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared OrElse
                    Not String.IsNullOrEmpty(formula.Text) Then Return formula?.Text

                If formula.SharedIndex Is Nothing Then Throw New IO.InvalidDataException("A shared formula has no group index.")
                Dim data = DirectCast(cell.Parent.Parent, SheetData)
                Dim group = LookupSharedFormulaGroup(data, formula.SharedIndex.Value)
                Return ResolveSharedFormulaText(group, sheetName, rowIndex, columnIndex, Nothing, allowSpillReferences:=True)
            End Using
        End Function

        ''' <summary>Reads the formula text stored in the worksheet's XLSX cell element.</summary>
        ''' <param name="sheetName">The name of the worksheet.</param>
        ''' <param name="rowIndex">The zero-based row index.</param>
        ''' <param name="columnIndex">The zero-based column index.</param>
        ''' <returns>The stored text, which can be empty for a shared-formula follower, or <see langword="Nothing"/> if the cell has no formula element.</returns>
        ''' <remarks>Use <see cref="LookupCellFormula(String, Integer, Integer)"/> to read the effective formula for copying or analysis.</remarks>
        Public Function LookupStoredCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Using LockWorkbookOperation()
                Return GetCell(sheetName, rowIndex, columnIndex)?.CellFormula?.Text
            End Using
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellErrorValue(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Using LockWorkbookOperation()
                Dim cell = GetCell(sheetName, rowIndex, columnIndex)
                If cell?.DataType?.Value = CellValues.Error Then Return cell.CellValue?.Text
                Return Nothing
            End Using
        End Function

        ''' <inheritdoc/>
        Public Overrides Function IsEmptyCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Using LockWorkbookOperation()
                Dim cell = GetCell(sheetName, rowIndex, columnIndex)
                Return cell Is Nothing OrElse (cell.CellFormula Is Nothing AndAlso cell.CellValue Is Nothing AndAlso cell.InlineString Is Nothing)
            End Using
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(cell As ExcelCell, value As T)
            ValidateAddress(cell)
            WriteCellValue(cell.SheetName, cell.RowIndex, cell.ColumnIndex, value)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Supports strings, booleans, finite numbers, dates and blank values. Dates use the workbook's date system.
        ''' A date written to a General cell acquires a date or time format. Other formats are retained.</remarks>
        Public Overrides Sub WriteCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer, value As T)
            WorkbookApplicationCallback.ThrowIfActive()
            Using LockWorkbookOperation()
                Dim item = PrepareCellValue(sheetName, rowIndex, columnIndex, value)
                EditCell(sheetName, rowIndex, columnIndex, item.Payload, numberFormat:=item.NumberFormat)
            End Using
        End Sub

        Private Function PrepareCellValue(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                          value As Object) As (Payload As Cell, NumberFormat As String)
            If Not TypeOf value Is DateTime Then Return (CreateCellPayload(value), Nothing)
            Dim serial = DirectCast(value, DateTime).ToOADate()
            If If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False) Then serial -= 1462
            Dim numberFormat As String = Nothing
            If String.Equals(LookupCellFormat(sheetName, rowIndex, columnIndex), "General", StringComparison.OrdinalIgnoreCase) Then
                If System.Math.Abs(serial) < 1 Then
                    numberFormat = "h:mm:ss AM/PM"
                Else
                    numberFormat = If(serial = System.Math.Truncate(serial), "m/d/yy", "m/d/yy h:mm")
                End If
            End If
            Return (CreateCellPayload(serial), numberFormat)
        End Function

        Private Function CreateCellPayload(value As Object) As Cell
            Dim payload As New Cell()
            If TypeOf value Is String Then
                payload.DataType = CellValues.InlineString
                Dim encoded = EncodeText(DirectCast(value, String))
                payload.InlineString = New InlineString(New Text(encoded) With {.Space = SpaceProcessingModeValues.Preserve})
            ElseIf TypeOf value Is Boolean Then
                payload.DataType = CellValues.Boolean
                payload.CellValue = New CellValue(If(CBool(value), "1", "0"))
            ElseIf TypeOf value Is FormulaError Then
                payload.DataType = CellValues.Error
                payload.CellValue = New CellValue(DirectCast(value, FormulaError).Code)
            ElseIf value IsNot Nothing Then
                Select Case Convert.GetTypeCode(value)
                    Case TypeCode.Single, TypeCode.Double
                        Dim number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                        If Double.IsNaN(number) OrElse Double.IsInfinity(number) Then Throw New ArgumentOutOfRangeException(NameOf(value), "An XLSX number must be finite.")
                        payload.CellValue = New CellValue(number.ToString("R", CultureInfo.InvariantCulture))
                    Case TypeCode.SByte, TypeCode.Byte, TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64, TypeCode.Decimal
                        payload.CellValue = New CellValue(Convert.ToString(value, CultureInfo.InvariantCulture))
                    Case Else
                        Throw UnsupportedOperation("Writing values of type " & value.GetType().Name)
                End Select
                If value.GetType().IsEnum Then Throw UnsupportedOperation("Writing enum values")
                payload.DataType = CellValues.Number
            End If
            Return payload
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Evaluates the formula before editing the cell when immediate calculation is requested.</remarks>
        Public Overrides Sub WriteCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String, immediatelyCalculateCellValue As Boolean)
            Using LockWorkbookOperation()
                If immediatelyCalculateCellValue Then EnsureCalculationEnabled()
                If String.IsNullOrWhiteSpace(formula) Then Throw New ArgumentException("A formula is required.", NameOf(formula))
                Dim expression = If(formula(0) = "="c, formula.Substring(1), formula)
                If String.IsNullOrWhiteSpace(expression) Then Throw New ArgumentException("A formula is required.", NameOf(formula))
                Dim replacement As New Cell With {.CellFormula = New CellFormula(expression)}
                If Not immediatelyCalculateCellValue Then
                    EditCell(sheetName, rowIndex, columnIndex, replacement, calculateOnEdit:=False)
                    Return
                End If

                Dim existing = GetCell(sheetName, rowIndex, columnIndex)
                If Not IsEditableSingleCellArray(existing, sheetName, rowIndex, columnIndex) AndAlso
                    IsGroupedFormulaCell(GetWorksheetPart(sheetName), sheetName, rowIndex, columnIndex, existing?.CellFormula, includeShared:=False) Then
                    Throw UnsupportedOperation("Editing cells in array or data-table formula ranges")
                End If
                Dim calculation As New FormulaCalculation(Me)
                Dim result = calculation.EvaluateReplacement(sheetName, rowIndex, columnIndex, replacement)
                EditCell(sheetName, rowIndex, columnIndex, replacement, calculateOnEdit:=False)
                calculation.Commit()
                ThrowIfFormulaError(sheetName, rowIndex, columnIndex, result)
            End Using
        End Sub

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

    End Class

End Namespace
