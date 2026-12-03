Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the output rectangles and input cells of saved What-If Data Tables.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Tables in worksheet order. Missing or deleted input cells are returned as null.</returns>
        Public Function GetWhatIfDataTables(sheetName As String) As IReadOnlyList(Of (Output As ExcelRange, RowInput As ExcelCell, ColumnInput As ExcelCell))
            Using LockWorkbookOperation()
                Dim formulas = GetSheetData(GetWorksheetPart(sheetName)).Descendants(Of CellFormula)()
                Return Array.AsReadOnly(formulas.Where(AddressOf IsWhatIfTableAnchor).Select(
                    Function(formula)
                        Dim output = New ExcelRange(sheetName, formula.Reference.Value)
                        Dim twoInputs = If(formula.DataTable2D?.Value, False)
                        Dim horizontal = twoInputs OrElse If(formula.DataTableRow?.Value, False)
                        Dim firstInput = If(If(formula.Input1Deleted?.Value, False), Nothing, ReadWhatIfInput(sheetName, formula.R1?.Value))
                        Dim secondInput = If(If(formula.Input2Deleted?.Value, False), Nothing, ReadWhatIfInput(sheetName, formula.R2?.Value))
                        Return (output, If(horizontal, firstInput, Nothing), If(twoInputs, secondInput, If(horizontal, Nothing, firstInput)))
                    End Function).ToArray())
            End Using
        End Function

        ''' <summary>Creates or replaces a What-If Data Table from input values and model formulas already on the worksheet.</summary>
        ''' <param name="range">Table rectangle including its top row and left column. Results start one row down and one column right.</param>
        ''' <param name="rowInputCell">Model cell that receives each value from the top row, or null for a column-only table.</param>
        ''' <param name="columnInputCell">Model cell that receives each value from the left column, or null for a row-only table.</param>
        ''' <param name="immediatelyCalculate">Whether to calculate and store all results immediately.</param>
        ''' <remarks>Input cells must be distinct and outside the table on the same worksheet. A two-input table reads the model formula
        ''' at the top-left corner. With one input, put the model formulas on the opposite edge. Replace an existing table with the
        ''' same result bounds or remove it first. Deferred calculation leaves the results to an explicit recalculation or Excel.</remarks>
        Public Sub SetWhatIfDataTable(range As ExcelRange, Optional rowInputCell As ExcelCell = Nothing,
                                      Optional columnInputCell As ExcelCell = Nothing, Optional immediatelyCalculate As Boolean = False)
            ValidateFormattingRange(range)
            If rowInputCell Is Nothing AndAlso columnInputCell Is Nothing Then Throw New ArgumentException("Expected at least one model input cell.")
            ValidateWhatIfInput(range, rowInputCell, NameOf(rowInputCell))
            ValidateWhatIfInput(range, columnInputCell, NameOf(columnInputCell))
            If rowInputCell IsNot Nothing AndAlso columnInputCell IsNot Nothing AndAlso
               rowInputCell.RowIndex = columnInputCell.RowIndex AndAlso rowInputCell.ColumnIndex = columnInputCell.ColumnIndex Then
                Throw New ArgumentException("The row and column input cells must be different.", NameOf(columnInputCell))
            End If
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            If first.RowIndex >= last.RowIndex OrElse first.ColumnIndex >= last.ColumnIndex Then
                Throw New ArgumentException("A Data Table needs a header row and column and at least one result cell.", NameOf(range))
            End If
            Dim output = CellRectangle(range.SheetName, first.RowIndex + 1, first.ColumnIndex + 1, last.RowIndex, last.ColumnIndex)
            Using LockWorkbookOperation()
                If immediatelyCalculate Then EnsureCalculationEnabled()
                Dim part = GetWorksheetPart(range.SheetName)
                ValidateWhatIfLocation(part, range)
                Dim existing = GetCell(range.SheetName, output.AddressStart.RowIndex, output.AddressStart.ColumnIndex)?.CellFormula
                Dim replacing = IsWhatIfTableAnchor(existing) AndAlso
                    String.Equals(WorksheetRuleAddress(New ExcelRange(range.SheetName, existing.Reference.Value)),
                                  WorksheetRuleAddress(output), StringComparison.OrdinalIgnoreCase)
                Dim data = GetSheetData(part)
                For Each area In GroupedFormulaRanges(part, range.SheetName, includeShared:=True)
                    If Not IntersectsRange(range, area) Then Continue For
                    If Not replacing OrElse Not String.Equals(WorksheetRuleAddress(area), WorksheetRuleAddress(output), StringComparison.OrdinalIgnoreCase) Then
                        Throw UnsupportedOperation("Creating a What-If Data Table across another formula group")
                    End If
                Next
                For Each entry In EnumerateWorksheetCells(data)
                    If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, output) Then Continue For
                    If entry.Value.CellMetaIndex IsNot Nothing OrElse entry.Value.ValueMetaIndex IsNot Nothing OrElse
                       (entry.Value.CellFormula IsNot Nothing AndAlso Not (replacing AndAlso entry.Value.CellFormula Is existing)) OrElse
                       (Not replacing AndAlso (entry.Value.CellValue IsNot Nothing OrElse entry.Value.InlineString IsNot Nothing)) Then
                        Throw UnsupportedOperation("Creating a What-If Data Table over existing output cell content")
                    End If
                Next
                Dim twoInputs = rowInputCell IsNot Nothing AndAlso columnInputCell IsNot Nothing
                If twoInputs Then
                    ValidateWhatIfModelCell(range.SheetName, first.RowIndex, first.ColumnIndex)
                ElseIf rowInputCell IsNot Nothing Then
                    For row = first.RowIndex + 1 To last.RowIndex
                        ValidateWhatIfModelCell(range.SheetName, row, first.ColumnIndex)
                    Next
                Else
                    For column = first.ColumnIndex + 1 To last.ColumnIndex
                        ValidateWhatIfModelCell(range.SheetName, first.RowIndex, column)
                    Next
                End If
                Dim definition As New CellFormula With {
                    .FormulaType = CellFormulaValues.DataTable, .Reference = output.AddressStart.Address & ":" & output.AddressEnd.Address,
                    .DataTable2D = twoInputs, .DataTableRow = rowInputCell IsNot Nothing,
                    .R1 = If(rowInputCell, columnInputCell).Address,
                    .R2 = If(twoInputs, New StringValue(columnInputCell?.Address), Nothing),
                    .CalculateCell = If(twoInputs, Nothing, New BooleanValue(True))
                }
                Using prepared = Clone()
                    prepared.InstallWhatIfTable(output, definition, replacing, immediatelyCalculate)
                    Using changes As New StagedWorkbookChanges()
                        changes.AddFrom(Me, prepared)
                        changes.Apply()
                    End Using
                End Using
            End Using
        End Sub

        ''' <summary>Removes a What-If Data Table and its stored results.</summary>
        ''' <param name="firstResultCell">Upper-left result cell, below and to the right of the table's headers.</param>
        ''' <returns>True when the cell anchored a table and it was removed.</returns>
        ''' <remarks>Retains the inputs, the model formulas, the headers and applicable result-cell styles.</remarks>
        Public Function RemoveWhatIfDataTable(firstResultCell As ExcelCell) As Boolean
            ValidateAddress(firstResultCell)
            ValidateCoordinates(firstResultCell.RowIndex, firstResultCell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim sheetName = firstResultCell.SheetName
                Dim part = GetWorksheetPart(sheetName)
                Dim formula = GetCell(sheetName, firstResultCell.RowIndex, firstResultCell.ColumnIndex)?.CellFormula
                If Not IsWhatIfTableAnchor(formula) Then Return False
                Dim output As New ExcelRange(sheetName, formula.Reference.Value)
                ValidateWhatIfLocation(part, output)
                Using prepared = Clone()
                    prepared.InstallWhatIfTable(output, Nothing, replacing:=True, immediatelyCalculate:=False)
                    Using changes As New StagedWorkbookChanges()
                        changes.AddFrom(Me, prepared)
                        changes.Apply()
                    End Using
                End Using
                Return True
            End Using
        End Function

        Private Shared Function IsWhatIfTableAnchor(formula As CellFormula) As Boolean
            Return If(formula?.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.DataTable AndAlso formula.Reference IsNot Nothing
        End Function

        Private Shared Function ReadWhatIfInput(sheetName As String, reference As String) As ExcelCell
            If String.IsNullOrEmpty(reference) Then Return Nothing
            Dim finish As Integer
            Dim address = ReadEndpoint(reference, 0, finish)
            If address Is Nothing OrElse Not address.IsCell OrElse finish <> reference.Length Then Return Nothing
            Return New ExcelCell(sheetName, address.Row, address.Column, ExcelCell.ValueTypes.All)
        End Function

        Private Shared Sub ValidateWhatIfInput(range As ExcelRange, input As ExcelCell, parameter As String)
            If input Is Nothing Then Return
            ValidateAddress(input)
            ValidateCoordinates(input.RowIndex, input.ColumnIndex)
            If Not String.Equals(input.SheetName, range.SheetName, StringComparison.OrdinalIgnoreCase) OrElse
               CellIsInRange(input.RowIndex, input.ColumnIndex, range) Then
                Throw New ArgumentException("Expected a model input outside the table on the same worksheet.", parameter)
            End If
        End Sub

        Private Sub ValidateWhatIfLocation(part As WorksheetPart, range As ExcelRange)
            If If(part.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) OrElse
               part.TableDefinitionParts.Any(Function(table) IntersectsRange(range, New ExcelRange(range.SheetName, CurrentTable(table).Reference.Value))) OrElse
               MergedCells(range.SheetName).Any(Function(item) IntersectsRange(range, item)) OrElse
               part.PivotTableParts.Any(Function(pivot)
                   Dim reference = pivot.PivotTableDefinition?.Location?.Reference?.Value
                   Return reference IsNot Nothing AndAlso IntersectsRange(range, New ExcelRange(range.SheetName, reference))
               End Function) Then Throw UnsupportedOperation("Editing a What-If Data Table intersecting protected, merged or table cells")
        End Sub

        Private Sub ValidateWhatIfModelCell(sheetName As String, row As Integer, column As Integer)
            Dim model = GetCell(sheetName, row, column)
            If model?.CellFormula Is Nothing Then Throw New ArgumentException("Expected a model formula at " & ExcelCell.LocalCellAddress(row, column) & ".")
        End Sub

        Private Sub InstallWhatIfTable(output As ExcelRange, definition As CellFormula, replacing As Boolean, immediatelyCalculate As Boolean)
            Dim first = output.AddressStart
            Dim part = GetWorksheetPart(output.SheetName)
            If replacing Then
                Dim data = GetSheetData(part)
                Dim anchor = GetCell(output.SheetName, first.RowIndex, first.ColumnIndex)
                Dim original As New SpillArea(anchor, Nothing, fixedSize:=True)
                ClearSpillChildResults(data.Descendants(Of Cell)(), {original})
                ClearFormulaResult(anchor)
                anchor.CellFormula = Nothing
                InvalidateGroupedFormulaRanges(part)
                _calculationChainInvalid = True
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End If
            If definition Is Nothing Then Return
            EditCell(output.SheetName, first.RowIndex, first.ColumnIndex, New Cell With {.CellFormula = definition}, calculateOnEdit:=False)
            UpdateDimension(part.Worksheet, output.SheetName, output.AddressEnd.RowIndex, output.AddressEnd.ColumnIndex)
            InvalidateGroupedFormulaRanges(part)
            If immediatelyCalculate Then RecalculateCell(output.SheetName, first.RowIndex, first.ColumnIndex, throwExceptionOnCalculationError:=False)
        End Sub

    End Class

End Namespace
