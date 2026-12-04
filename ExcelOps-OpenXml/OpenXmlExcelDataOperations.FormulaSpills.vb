Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SpillErrorCode As String = "#SPILL!"

        Private Shared Function IsSpillPlaceholder(cell As Cell) As Boolean
            Dim formula = cell?.CellFormula
            Return formula IsNot Nothing AndAlso String.IsNullOrEmpty(formula.Text) AndAlso If(formula.CalculateCell?.Value, False) AndAlso
                If(formula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Normal
        End Function

        Private Shared Iterator Function ReadDynamicSpills(metadata As Metadata, cells As IEnumerable(Of Cell)) As IEnumerable(Of SpillArea)
            If metadata Is Nothing Then Return
            For Each cell In cells
                If IsDynamicFormulaAnchor(metadata, cell) Then Yield New SpillArea(cell, Nothing)
            Next
        End Function

        Private Shared Iterator Function ReadCalculatedArrayRanges(metadata As Metadata, cells As IEnumerable(Of Cell)) As IEnumerable(Of SpillArea)
            For Each cell In cells
                Dim formula = cell.CellFormula
                Dim kind = If(formula?.FormulaType?.Value, CellFormulaValues.Normal)
                If kind <> CellFormulaValues.Array AndAlso kind <> CellFormulaValues.DataTable Then Continue For
                If formula.Reference Is Nothing Then Continue For
                If kind = CellFormulaValues.DataTable Then
                    Yield New SpillArea(cell, Nothing, fixedSize:=True)
                ElseIf IsDynamicFormulaAnchor(metadata, cell) Then
                    Yield New SpillArea(cell, Nothing)
                ElseIf formula.Reference.Value.Contains(":"c) Then
                    Dim group As New SpillArea(cell, Nothing, fixedSize:=True)
                    If group.Height > 1 OrElse group.Width > 1 Then Yield group
                End If
            Next
        End Function

        Private NotInheritable Partial Class FormulaCalculation

            Private Function EvaluateSpillReference(arguments As IReadOnlyList(Of FormulaExpression), formulaCell As ExcelCell) As Object
                If arguments.Count <> 1 Then Return New FormulaError("#VALUE!")
                Dim argument = EvaluateExpression(arguments(0), formulaCell)
                If TypeOf argument Is FormulaError Then Return argument
                Dim reference = TryCast(argument, FormulaArea)
                If reference Is Nothing OrElse reference.FirstRow <> reference.LastRow OrElse reference.FirstColumn <> reference.LastColumn Then
                    Return New FormulaError("#REF!")
                End If
                If reference.WorkbookIndex.HasValue OrElse (reference.SourceWorkbook IsNot Nothing AndAlso reference.SourceWorkbook IsNot _owner) Then
                    Throw New NotSupportedException("Spill references across workbooks are outside the supported calculation scope.")
                End If

                Dim worksheet As WorksheetSnapshot = Nothing
                If Not _worksheets.TryGetValue(reference.Sheet, worksheet) Then Return New FormulaError("#REF!")
                Dim coordinates = (reference.FirstRow, reference.FirstColumn)
                Dim spill As SpillArea = Nothing
                If Not worksheet.SpillAnchors.TryGetValue(coordinates, spill) Then
                    Dim cell As Cell = Nothing
                    worksheet.Cells.TryGetValue(coordinates, cell)
                    Dim definition = cell?.CellFormula
                    Dim kind = If(definition?.FormulaType?.Value, CellFormulaValues.Normal)
                    If definition IsNot Nothing AndAlso (kind = CellFormulaValues.Normal OrElse kind = CellFormulaValues.Shared) Then Return reference
                    Return New FormulaError("#REF!")
                End If
                If spill.FixedSize Then Return New FormulaError("#REF!")
                Dim anchorValue = ReadCell(worksheet.Name, coordinates.FirstRow, coordinates.FirstColumn)
                If TypeOf anchorValue Is FormulaError Then Return anchorValue
                Dim matrix As FormulaMatrix = Nothing
                If Not worksheet.SpillResults.TryGetValue(spill, matrix) OrElse matrix Is Nothing Then Return New FormulaError("#REF!")
                Return SliceArea(reference, 0, 0, matrix.Rows - 1, matrix.Columns - 1)
            End Function

            Private Sub RecalculateSpillAnchors(worksheet As WorksheetSnapshot)
                For Each anchor In worksheet.SpillAnchors.Keys
                    ReadCell(worksheet.Name, anchor.RowIndex, anchor.ColumnIndex)
                Next
            End Sub

            Private Function ReadSpillCell(worksheet As WorksheetSnapshot, row As Integer, column As Integer, ByRef value As Object) As Boolean
                Dim coordinates = (row, column)
                Dim owner As SpillArea = Nothing
                If worksheet.SpillChildren.TryGetValue(coordinates, owner) Then
                    value = If(worksheet.SpillResults(owner).At(row - owner.First.Row, column - owner.First.Column), 0.0)
                Else
                    owner = worksheet.SpillAnchors.Values.FirstOrDefault(Function(spill) spill.Contains(row, column))
                    If owner Is Nothing Then Return False
                    If owner.DataTable AndAlso UsesSavedDataTableResults Then
                        Dim stored As Cell = Nothing
                        worksheet.Cells.TryGetValue(coordinates, stored)
                        value = ReadStoredCalculationValue(worksheet, row, column, stored)
                        Return True
                    End If
                    ReadCell(worksheet.Name, owner.First.Row, owner.First.Column)
                    If worksheet.SpillChildren.TryGetValue(coordinates, owner) Then
                        value = If(worksheet.SpillResults(owner).At(row - owner.First.Row, column - owner.First.Column), 0.0)
                    Else
                        Return True
                    End If
                End If
                Return True
            End Function

            Private Function StageSpill(worksheet As WorksheetSnapshot, spill As SpillArea, result As Object) As Object
                ' A saved dynamic anchor can return a scalar or an error after its inputs change.
                Dim matrix = TryCast(result, FormulaMatrix)
                If spill.FixedSize Then
                    matrix = AsMatrix(result)
                    If matrix.Rows <> spill.Height OrElse matrix.Columns <> spill.Width Then matrix = ResizeFixedArray(spill, matrix)
                ElseIf matrix Is Nothing AndAlso TypeOf result Is FormulaArea AndAlso IsMultiValue(result) Then
                    matrix = AsMatrix(result)
                End If
                If matrix Is Nothing Then
                    worksheet.SpillResults(spill) = Nothing
                    Dim anchor = worksheet.Cells((spill.First.Row, spill.First.Column))
                    Return ApplyDisplayedPrecision(If(Scalar(result), 0.0), worksheet, anchor, spill.First.Column)
                End If

                If _run.Active.Any(Function(cell) _run.IterationCells.Contains(cell)) Then
                    Throw New NotSupportedException("Spilled array results in an iterative cycle are outside the supported calculation scope.")
                End If
                Dim bottom = spill.First.Row + matrix.Rows - 1
                Dim right = spill.First.Column + matrix.Columns - 1
                If bottom >= RowCount OrElse right >= ColumnCount OrElse
                    SpillIsBlocked(worksheet, spill, bottom, right) Then
                    If spill.FixedSize Then Throw New NotSupportedException("The fixed array output range is obstructed.")
                    worksheet.SpillResults(spill) = Nothing
                    Return New FormulaError(SpillErrorCode)
                End If

                If matrix.Values.Any(Function(item) TypeOf item Is FormulaArea) Then
                    matrix = New FormulaMatrix(matrix.Rows, matrix.Columns, matrix.Values.Select(
                        Function(item) If(TypeOf item Is FormulaArea, CObj(New FormulaError("#VALUE!")), item)).ToArray())
                End If
                If _precisionAsDisplayed Then
                    Dim values = DirectCast(matrix.Values.Clone(), Object())
                    For row = spill.First.Row To bottom
                        For column = spill.First.Column To right
                            Dim cell As Cell = Nothing
                            worksheet.Cells.TryGetValue((row, column), cell)
                            Dim index = (row - spill.First.Row) * matrix.Columns + column - spill.First.Column
                            values(index) = ApplyDisplayedPrecision(values(index), worksheet, cell, column)
                        Next
                    Next
                    matrix = New FormulaMatrix(matrix.Rows, matrix.Columns, values)
                End If
                worksheet.SpillResults(spill) = matrix
                For row = spill.First.Row To bottom
                    For column = spill.First.Column To right
                        If row = spill.First.Row AndAlso column = spill.First.Column Then Continue For
                        worksheet.SpillChildren.Add((row, column), spill)
                    Next
                Next
                Return If(matrix.At(0, 0), 0.0)
            End Function

            Private Shared Function ResizeFixedArray(group As SpillArea, matrix As FormulaMatrix) As FormulaMatrix
                Dim values = AllocateMatrixValues(group.Height, group.Width)
                For row = 0 To group.Height - 1
                    For column = 0 To group.Width - 1
                        values(row * group.Width + column) = matrix.BroadcastAt(row, column)
                    Next
                Next
                Return New FormulaMatrix(group.Height, group.Width, values)
            End Function

            Private Function SpillIsBlocked(worksheet As WorksheetSnapshot, spill As SpillArea, bottom As Integer, right As Integer) As Boolean
                For Each range In worksheet.Part.Worksheet.Elements(Of MergeCells)().SelectMany(Function(group) group.Elements(Of MergeCell)()).
                        Select(Function(merge) merge.Reference.Value).
                        Concat(worksheet.Part.TableDefinitionParts.Select(Function(part) part.Table.Reference.Value))
                    Dim bounds = New ExcelRange(worksheet.Name, range)
                    If bounds.AddressStart.RowIndex <= bottom AndAlso bounds.AddressEnd.RowIndex >= spill.First.Row AndAlso
                       bounds.AddressStart.ColumnIndex <= right AndAlso bounds.AddressEnd.ColumnIndex >= spill.First.Column Then Return True
                Next

                For row = spill.First.Row To bottom
                    For column = spill.First.Column To right
                        If row = spill.First.Row AndAlso column = spill.First.Column Then Continue For
                        Dim coordinates = (row, column)
                        Dim cell As Cell = Nothing
                        worksheet.Cells.TryGetValue(coordinates, cell)
                        Dim inPreviousSpill = spill.Contains(row, column)
                        If cell?.CellMetaIndex IsNot Nothing OrElse worksheet.SpillChildren.ContainsKey(coordinates) Then Return True
                        If cell?.CellFormula IsNot Nothing AndAlso Not (inPreviousSpill AndAlso IsSpillPlaceholder(cell)) Then Return True
                        If inPreviousSpill Then Continue For
                        If cell?.CellValue IsNot Nothing OrElse cell?.InlineString IsNot Nothing OrElse
                            _owner.IsGroupedFormulaCell(worksheet.Part, worksheet.Name, row, column, Nothing) Then Return True
                    Next
                Next
                Return False
            End Function

            Private Sub CommitSpillResults()
                For Each worksheet In _worksheets.Values
                    If worksheet.SpillResults.Count = 0 Then Continue For
                    For Each entry In worksheet.SpillResults
                        Dim oldRange = entry.Key
                        Dim matrix = entry.Value
                        Dim bottom = oldRange.First.Row + If(matrix?.Rows, 1) - 1
                        Dim right = oldRange.First.Column + If(matrix?.Columns, 1) - 1
                        If bottom < oldRange.Last.Row OrElse right < oldRange.Last.Column Then
                            For Each item In worksheet.Cells
                                Dim row = item.Key.RowIndex
                                Dim column = item.Key.ColumnIndex
                                If item.Value.CellMetaIndex Is Nothing AndAlso oldRange.Contains(row, column) AndAlso
                                   (row > bottom OrElse column > right) AndAlso
                                   (item.Value.CellFormula Is Nothing OrElse IsSpillPlaceholder(item.Value)) Then
                                    item.Value.CellFormula = Nothing
                                    ClearStoredCellResult(item.Value)
                                End If
                            Next
                        End If
                        If bottom <> oldRange.Last.Row OrElse right <> oldRange.Last.Column Then
                            Dim anchor = worksheet.Cells((oldRange.First.Row, oldRange.First.Column))
                            Dim address = ExcelCell.LocalCellAddress(oldRange.First.Row, oldRange.First.Column)
                            anchor.CellFormula.Reference = If(bottom = oldRange.First.Row AndAlso right = oldRange.First.Column,
                                address, address & ":" & ExcelCell.LocalCellAddress(bottom, right))
                            _owner.InvalidateGroupedFormulaRanges(worksheet.Part)
                            _owner._calculationChainInvalid = True
                        End If
                    Next

                    Dim insertion As SpillCellInsertion = Nothing
                    For Each entry In worksheet.SpillChildren.OrderBy(Function(item) item.Key.RowIndex).
                            ThenBy(Function(item) item.Key.ColumnIndex)
                        Dim row = entry.Key.RowIndex
                        Dim column = entry.Key.ColumnIndex
                        Dim spill = entry.Value
                        Dim matrix = worksheet.SpillResults(spill)
                        Dim cell As Cell = Nothing
                        If Not worksheet.Cells.TryGetValue(entry.Key, cell) Then
                            If insertion Is Nothing Then insertion = New SpillCellInsertion(GetSheetData(worksheet.Part))
                            cell = insertion.GetOrInsert(row, column)
                        End If
                        WriteCachedResult(cell, If(matrix.At(row - spill.First.Row, column - spill.First.Column), 0.0))
                    Next
                    For Each entry In worksheet.SpillResults
                        If entry.Value Is Nothing Then Continue For
                        UpdateDimension(worksheet.Part.Worksheet, worksheet.Name,
                            entry.Key.First.Row + entry.Value.Rows - 1, entry.Key.First.Column + entry.Value.Columns - 1)
                    Next
                Next
            End Sub

            Private NotInheritable Class SpillCellInsertion
                Private ReadOnly _data As SheetData
                Private _rowIndex As Integer = -1
                Private _row As Row
                Private _nextCell As Cell
                Private _nextColumn As Integer
                Private _extension As ExtensionList

                Friend Sub New(data As SheetData)
                    _data = data
                End Sub

                Friend Function GetOrInsert(row As Integer, column As Integer) As Cell
                    ' Spill outputs arrive in worksheet order. Reuse the position within each row.
                    If _rowIndex <> row Then
                        _rowIndex = row
                        _row = FindRow(_data, row, True)
                        _extension = _row.GetFirstChild(Of ExtensionList)()
                        _nextCell = _row.GetFirstChild(Of Cell)()
                        _nextColumn = If(_nextCell Is Nothing, -1, WorksheetCellColumn(_nextCell, -1))
                    End If
                    While _nextCell IsNot Nothing AndAlso _nextColumn < column
                        _nextCell = _nextCell.NextSibling(Of Cell)()
                        If _nextCell IsNot Nothing Then _nextColumn = WorksheetCellColumn(_nextCell, _nextColumn)
                    End While
                    If _nextCell IsNot Nothing AndAlso _nextColumn = column Then Return _nextCell
                    Dim cell As New Cell With {.CellReference = ExcelCell.LocalCellAddress(row, column)}
                    Return _row.InsertBefore(cell, If(DirectCast(_nextCell, OpenXmlElement), _extension))
                End Function
            End Class

        End Class

    End Class

End Namespace
