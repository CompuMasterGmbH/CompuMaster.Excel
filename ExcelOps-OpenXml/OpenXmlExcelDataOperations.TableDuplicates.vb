Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Removes repeated data records from an Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="keyColumns">Distinct zero-based field positions compared by their displayed values.</param>
        ''' <returns>Number of data records removed.</returns>
        ''' <remarks>Retains the first occurrence across all data rows. Moves ordinary formulas, updates relative references within moved
        ''' formulas, and retains calculated-column definitions, totals, and supported filter and sort criteria. Cells outside the table stay in place.</remarks>
        Public Function RemoveExcelTableDuplicates(sheetName As String, tableName As String, keyColumns As IReadOnlyList(Of Integer)) As Integer
            If keyColumns Is Nothing Then Throw New ArgumentNullException(NameOf(keyColumns))
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName)
                Dim part = FindTableForFiltering(sheet, tableName)
                Dim table As New StructuralTable(sheet, sheetName, part, CurrentTable(part))
                Dim keys = keyColumns.ToArray()
                Dim width = table.Last.Column - table.First.Column + 1
                If keys.Length = 0 OrElse keys.Distinct().Count() <> keys.Length OrElse keys.Any(Function(key) key < 0 OrElse key >= width) Then
                    Throw New ArgumentException("Expected distinct key fields within the table.", NameOf(keyColumns))
                End If
                ValidateLocallyEditableTable(sheet, part, table.Source, "Removing table duplicates")
                If If(table.Source.InsertRow?.Value, False) OrElse table.FirstDataRow >= table.LastDataRow Then Return 0
                Dim compare = New DuplicateColumnsComparer(StringComparer.Create(LoadOptions.FormulaEvaluationCulture, ignoreCase:=True))
                Dim seen As New HashSet(Of String())(compare)
                Dim kept As New List(Of Integer)
                For row = table.FirstDataRow To table.LastDataRow
                    Dim identity = keys.Select(Function(column) LookupCellFormattedText(sheetName, row, table.First.Column + column)).ToArray()
                    If seen.Add(identity) Then kept.Add(row)
                Next
                Dim removed = table.LastDataRow - table.FirstDataRow + 1 - kept.Count
                If removed = 0 Then Return 0

                Using prepared = Clone()
                    prepared.CompactExcelTableRows(sheetName, tableName, kept)
                    Using changes As New StagedWorkbookChanges()
                        changes.AddFrom(Me, prepared)
                        changes.Apply()
                    End Using
                End Using
                Return removed
            End Using
        End Function

        Private Sub CompactExcelTableRows(sheetName As String, tableName As String, kept As List(Of Integer))
            Dim sheet = GetWorksheetPart(sheetName)
            Dim tablePart = FindTableForFiltering(sheet, tableName)
            Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
            Dim bounds As New StructuralTable(sheet, sheetName, tablePart, table)
            Dim range As New ExcelRange(sheetName, table.Reference.Value)
            ValidateAdvancedSortRange(sheet, range, bounds.FirstDataRow, bounds.LastDataRow, leftToRight:=False,
                allowUniformConditionalRules:=False, operation:="Removing table duplicates")
            If MergedCells(sheetName).Any(Function(item) IntersectsRange(range, item)) Then Throw UnsupportedOperation("Removing table duplicates across merged cells")
            RejectSortedAnnotations(sheet, range, "Removing table duplicates")
            Dim filter = table.GetFirstChild(Of AutoFilter)()
            Dim oldVisibility As IReadOnlyList(Of (Index As Integer, Hidden As Boolean)) = Nothing
            If HasTableFilterCriteria(filter) Then
                Dim filterRange = TableFilterRange(sheetName, table)
                EnsureNoOtherFiltersInRange(sheet, filterRange, tablePart)
                oldVisibility = PrepareValueFilterVisibility(filterRange, filter, Nothing, Nothing, Nothing)
            End If

            Dim data = GetSheetData(sheet)
            Dim tableNames = WorkbookPart.WorksheetParts.SelectMany(Function(item) item.TableDefinitionParts).
                Select(Function(item) CurrentTable(item).DisplayName.Value).ToHashSet(StringComparer.OrdinalIgnoreCase)
            Dim sharedFormulas = ValidateDuplicateFormulaCells(sheet, bounds)
            If bounds.TotalsCount > 0 Then kept.Add(bounds.Last.Row)
            Dim nextRow = bounds.FirstDataRow
            For Each source In kept
                For column = bounds.First.Column To bounds.Last.Column
                    Dim cell = GetCell(sheetName, source, column)
                    Dim replacement = If(cell Is Nothing, Nothing, DirectCast(cell.CloneNode(True), Cell))
                    Dim formula = replacement?.CellFormula
                    If formula IsNot Nothing Then
                        If If(formula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared Then
                            MakeIndividualFormula(formula, ResolveSharedFormulaText(formula, sharedFormulas, sheetName, source, column, Nothing, True))
                        End If
                        If source <> nextRow Then
                            formula.Text = RewriteFormula(formula.Text, sheetName, sheetName, Nothing, Nothing, False, tableNames,
                                copyRowOffset:=nextRow - source, allowSpillReferences:=True)
                            ClearFormulaResult(replacement)
                        End If
                    End If
                    WriteRangeCellCopy(data, nextRow, column, replacement)
                Next
                nextRow += 1
            Next
            For row = nextRow To bounds.Last.Row
                For column = bounds.First.Column To bounds.Last.Column
                    WriteRangeCellCopy(data, row, column, Nothing)
                Next
            Next

            bounds.TargetLastRow = nextRow - 1
            table.Reference = bounds.FormatRange(bounds.TargetLastRow)
            Dim shift As New StructuralShift(True, nextRow, 0, bounds.First.Column, bounds.Last.Column - bounds.First.Column + 1, False)
            ShiftTableSortState(table.GetFirstChild(Of SortState)(), bounds, bounds.TotalsCount, shift)
            ShiftTableSortState(filter?.GetFirstChild(Of SortState)(), bounds, bounds.TotalsCount, shift)
            If bounds.TotalsCount > 0 Then
                For Each column In table.TableColumns.Elements(Of TableColumn)()
                    If column.TotalsRowFormula Is Nothing Then Continue For
                    column.TotalsRowFormula.Text = RewriteFormula(column.TotalsRowFormula.Text, sheetName, sheetName, Nothing, Nothing, False,
                        tableNames, copyRowOffset:=bounds.TargetLastRow - bounds.Last.Row, allowSpillReferences:=True)
                Next
            End If
            If filter IsNot Nothing Then
                Dim filterRange = TableFilterRange(sheetName, table)
                filter.Reference = WorksheetRuleAddress(filterRange)
            End If
            _changedSheets.Add(sheet)
            _changedTables(tablePart) = table
            InvalidateGroupedFormulaRanges(sheet)
            ResetCalculationDependencies()
            RecalculationRequired = True
            If oldVisibility IsNot Nothing Then
                ApplyValueFilterVisibility(data, oldVisibility)
                Dim filterRange = TableFilterRange(sheetName, table)
                CalculateDuplicateFilterOperands(filterRange, filter)
                ApplyValueFilterVisibility(data, PrepareValueFilterVisibility(filterRange, Nothing, filter, Nothing, Nothing))
            End If
        End Sub

        Private Function ValidateDuplicateFormulaCells(sheet As WorksheetPart, table As StructuralTable) As Dictionary(Of UInteger, SharedFormulaGroup)
            Dim data = GetSheetData(sheet)
            Dim sharedFormulas = ReadSharedFormulaGroups(data.Descendants(Of Cell)())
            For row = table.FirstDataRow To table.Last.Row
                For column = table.First.Column To table.Last.Column
                    Dim cell = GetCell(table.SheetName, row, column)
                    If IsGroupedFormulaCell(sheet, table.SheetName, row, column, cell?.CellFormula, includeShared:=False) Then
                        Throw UnsupportedOperation("Removing table duplicates through an array or spill formula")
                    End If
                    If If(cell?.CellFormula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared Then Continue For
                    Dim group As SharedFormulaGroup = Nothing
                    If cell.CellFormula.SharedIndex Is Nothing OrElse Not sharedFormulas.TryGetValue(cell.CellFormula.SharedIndex.Value, group) OrElse
                       group.First.Row < table.FirstDataRow OrElse group.Last.Row > table.Last.Row OrElse
                       group.First.Column < table.First.Column OrElse group.Last.Column > table.Last.Column Then
                        Throw UnsupportedOperation("Removing table duplicates through only part of a shared formula group")
                    End If
                Next
            Next
            Return sharedFormulas
        End Function

        Private Sub CalculateDuplicateFilterOperands(range As ExcelRange, filter As AutoFilter)
            For Each field In filter.Elements(Of FilterColumn)()
                If Not field.HasChildren Then Continue For
                Dim column = range.AddressStart.ColumnIndex + CInt(field.ColumnId.Value)
                For row = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                    If IsMissingFormulaResult(GetCell(range.SheetName, row, column)) Then
                        RecalculateCell(range.SheetName, row, column, throwExceptionOnCalculationError:=False)
                    End If
                Next
            Next
        End Sub

    End Class

End Namespace
