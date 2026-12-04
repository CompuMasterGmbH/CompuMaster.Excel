Imports System.Globalization
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const AdvancedDatabaseName As String = "_xlnm._FilterDatabase"
        Private Const AdvancedCriteriaName As String = "_xlnm.Criteria"

        ''' <summary>Finds rows that satisfy an Excel advanced-filter criteria range.</summary>
        ''' <param name="dataRange">Source rectangle including distinct text headers.</param>
        ''' <param name="criteriaRange">Criteria rectangle with its header row. Conditions on each row are combined with AND. Separate rows are combined with OR.</param>
        ''' <param name="uniqueOnly">Whether to return only the first matching row of identical displayed values.</param>
        ''' <returns>Zero-based worksheet row numbers, in source order.</returns>
        Public Function FindAdvancedFilterRows(dataRange As ExcelRange, criteriaRange As ExcelRange,
                                               Optional uniqueOnly As Boolean = False) As IReadOnlyList(Of Integer)
            Using LockWorkbookOperation()
                Return Array.AsReadOnly(EvaluateAdvancedFilterRows(dataRange, criteriaRange, uniqueOnly))
            End Using
        End Function

        ''' <summary>Applies an advanced criteria range to worksheet rows and stores the native filter ranges.</summary>
        ''' <param name="dataRange">Source rectangle including distinct text headers.</param>
        ''' <param name="criteriaRange">Criteria rectangle including its header row.</param>
        ''' <param name="uniqueOnly">Whether to hide repeated matches with identical displayed values.</param>
        ''' <remarks>Removes the worksheet AutoFilter and recalculates hidden flags within the filter range, retaining collapsed outlines.
        ''' Excel stores the list and criteria ranges. The uniqueness option must be supplied again when reapplying.</remarks>
        Public Sub ApplyWorksheetAdvancedFilter(dataRange As ExcelRange, criteriaRange As ExcelRange,
                                                Optional uniqueOnly As Boolean = False)
            ValidateFormattingRange(dataRange)
            ValidateFormattingRange(criteriaRange)
            Using LockWorkbookOperation()
                ApplyAdvancedFilterCore(dataRange, criteriaRange, uniqueOnly)
            End Using
        End Sub

        ''' <summary>Reads the saved worksheet advanced-filter ranges.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the source rows.</param>
        ''' <returns>The stored ranges, or null when the worksheet has no advanced-filter criteria and source names.</returns>
        Public Function GetWorksheetAdvancedFilter(sheetName As String) As (DataRange As ExcelRange, CriteriaRange As ExcelRange)?
            Using LockWorkbookOperation()
                Return ReadAdvancedFilterRanges(sheetName)
            End Using
        End Function

        ''' <summary>Reapplies the saved advanced filter to the current source and criteria cells.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the source rows.</param>
        ''' <param name="uniqueOnly">Whether to hide repeated matches with identical displayed values.</param>
        Public Sub ReapplyWorksheetAdvancedFilter(sheetName As String, Optional uniqueOnly As Boolean = False)
            Using LockWorkbookOperation()
                Dim saved = ReadAdvancedFilterRanges(sheetName)
                If Not saved.HasValue Then Return
                ApplyAdvancedFilterCore(saved.Value.DataRange, saved.Value.CriteriaRange, uniqueOnly)
            End Using
        End Sub

        ''' <summary>Shows rows hidden by a saved advanced filter while retaining collapsed outlines.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the source rows.</param>
        ''' <remarks>The saved list and criteria ranges remain available for reapplying. Individual hidden flags inside the source range are recalculated.</remarks>
        Public Sub ClearWorksheetAdvancedFilter(sheetName As String)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                If part.Worksheet.GetFirstChild(Of AutoFilter)() IsNot Nothing OrElse Not If(part.Worksheet.SheetProperties?.FilterMode?.Value, False) Then Return
                Dim saved = ReadAdvancedFilterRanges(sheetName)
                If Not saved.HasValue Then Return
                Dim range = saved.Value.DataRange
                EnsureNoOtherFiltersInRange(part, range, Nothing)
                ApplyValueFilterVisibility(GetSheetData(part), PrepareAdvancedFilterVisibility(part, range, Nothing, Nothing))
                RefreshTableWorksheetFilterMode(part)
                MarkAdvancedFilterChanged(part)
            End Using
        End Sub

        ''' <summary>Copies the values of rows selected by an Excel advanced-filter criteria range.</summary>
        ''' <param name="dataRange">Source rectangle including distinct text headers.</param>
        ''' <param name="criteriaRange">Criteria rectangle including its header row.</param>
        ''' <param name="destination">Upper-left cell of the output area.</param>
        ''' <param name="sourceColumns">Optional zero-based column offsets in output order. Null copies all columns.</param>
        ''' <param name="uniqueOnly">Whether to copy only the first matching row of identical displayed values.</param>
        ''' <param name="includeHeaders">Whether to write the selected column captions first.</param>
        ''' <returns>Number of copied data rows.</returns>
        Public Function CopyAdvancedFilterRows(dataRange As ExcelRange, criteriaRange As ExcelRange, destination As ExcelCell,
                                               Optional sourceColumns As IReadOnlyList(Of Integer) = Nothing,
                                               Optional uniqueOnly As Boolean = False, Optional includeHeaders As Boolean = True) As Integer
            Using LockWorkbookOperation()
                Dim matched = EvaluateAdvancedFilterRows(dataRange, criteriaRange, uniqueOnly)
                Dim first = dataRange.AddressStart
                Dim width = dataRange.AddressEnd.ColumnIndex - first.ColumnIndex + 1
                Dim columns = If(sourceColumns?.ToArray(), Enumerable.Range(0, width).ToArray())
                If columns.Length = 0 OrElse columns.Distinct().Count() <> columns.Length OrElse columns.Any(Function(column) column < 0 OrElse column >= width) Then
                    Throw New ArgumentException("Expected distinct column offsets within the list range.", NameOf(sourceColumns))
                End If
                Dim rows = If(includeHeaders, {first.RowIndex}.Concat(matched).ToArray(), matched)
                If rows.Length = 0 Then Return 0
                Dim values(rows.Length - 1, columns.Length - 1) As Object
                For row = 0 To rows.Length - 1
                    For column = 0 To columns.Length - 1
                        Dim field = first.ColumnIndex + columns(column)
                        Dim value = LookupCellValueAsObject(dataRange.SheetName, rows(row), field, FormulaCalculationMode.UseCachedValueOnly)
                        Dim stored = GetCell(dataRange.SheetName, rows(row), field)
                        If stored?.DataType?.Value = CellValues.Error AndAlso TypeOf value Is String Then value = New FormulaError(CStr(value))
                        values(row, column) = value
                    Next
                Next
                WriteRangeValues(destination, values)
                Return matched.Length
            End Using
        End Function

        Private Sub ApplyAdvancedFilterCore(dataRange As ExcelRange, criteriaRange As ExcelRange, uniqueOnly As Boolean)
            Dim sheetName = dataRange.SheetName
            Dim part = GetWorksheetPart(sheetName)
            Dim currentAuto = part.Worksheet.GetFirstChild(Of AutoFilter)()
            Dim old As ExcelRange = Nothing
            If HasTableFilterCriteria(currentAuto) AndAlso currentAuto.Reference IsNot Nothing Then
                old = New ExcelRange(sheetName, currentAuto.Reference.Value)
            ElseIf currentAuto Is Nothing AndAlso If(part.Worksheet.SheetProperties?.FilterMode?.Value, False) Then
                Dim saved = ReadAdvancedFilterRanges(sheetName)
                If saved.HasValue Then old = saved.Value.DataRange
            End If
            EnsureNoOtherFiltersInRange(part, dataRange, Nothing)
            If old IsNot Nothing Then EnsureNoOtherFiltersInRange(part, old, Nothing)
            Dim matched As New HashSet(Of Integer)(EvaluateAdvancedFilterRows(dataRange, criteriaRange, uniqueOnly))

            Dim scope = GetDefinedNameScope(WorkbookPart.Workbook, sheetName).Value
            StoreAdvancedFilterName(AdvancedDatabaseName, scope, QualifiedRangeAddress(dataRange), hidden:=True)
            StoreAdvancedFilterName(AdvancedCriteriaName, scope, QualifiedRangeAddress(criteriaRange), hidden:=False)
            currentAuto?.Remove()
            If part.Worksheet.SheetProperties Is Nothing Then part.Worksheet.AddChild(New SheetProperties())
            ApplyValueFilterVisibility(GetSheetData(part), PrepareAdvancedFilterVisibility(part, old, dataRange, matched))
            RefreshTableWorksheetFilterMode(part)
            If matched.Count < dataRange.AddressEnd.RowIndex - dataRange.AddressStart.RowIndex Then
                part.Worksheet.SheetProperties.FilterMode = True
            End If
            MarkAdvancedFilterChanged(part)
        End Sub

        Private Function ReadAdvancedFilterRanges(sheetName As String) As (DataRange As ExcelRange, CriteriaRange As ExcelRange)?
            Dim scope = GetDefinedNameScope(WorkbookPart.Workbook, sheetName)
            Dim list = FindScopedName(WorkbookPart.Workbook, AdvancedDatabaseName, scope)
            Dim criteria = FindScopedName(WorkbookPart.Workbook, AdvancedCriteriaName, scope)
            If list Is Nothing OrElse criteria Is Nothing Then Return Nothing
            Dim source = ReadAdvancedFilterRange(list.Text, sheetName)
            If Not TableNamesEqual(source.SheetName, sheetName) Then
                Throw New NotSupportedException("The saved advanced filter refers to a data range on a different worksheet.")
            End If
            Return (source, ReadAdvancedFilterRange(criteria.Text, sheetName))
        End Function

        Private Function ReadAdvancedFilterRange(formula As String, scopeSheet As String) As ExcelRange
            If String.IsNullOrEmpty(formula) Then Throw New NotSupportedException("A saved advanced-filter range has no address.")
            If formula(0) = "="c Then formula = formula.Substring(1)
            Dim prefix = FormulaSheet.Match(formula, 0)
            Dim external As Boolean
            Dim sheetName = If(prefix.Success, SheetNameFromToken(WorkbookPart, prefix, external), scopeSheet)
            If external Then Throw New NotSupportedException("A saved advanced-filter range refers to a different workbook.")
            Dim bounds = ReadStructuralRange(formula.Substring(If(prefix.Success, prefix.Length, 0)), allowAbsolute:=True)
            Return CellRectangle(sheetName, bounds.First.Row, bounds.First.Column, bounds.Last.Row, bounds.Last.Column)
        End Function

        Private Sub StoreAdvancedFilterName(name As String, scope As UInteger, address As String, hidden As Boolean)
            Dim workbook = WorkbookPart.Workbook
            Dim definition = FindScopedName(workbook, name, scope)
            If definition Is Nothing Then
                If workbook.DefinedNames Is Nothing Then workbook.DefinedNames = New DefinedNames()
                definition = New DefinedName With {.Name = name, .LocalSheetId = scope}
                workbook.DefinedNames.AppendChild(definition)
            End If
            definition.Hidden = If(hidden, New DocumentFormat.OpenXml.BooleanValue(True), Nothing)
            definition.Text = address
        End Sub

        Private Function PrepareAdvancedFilterVisibility(part As WorksheetPart, old As ExcelRange, current As ExcelRange,
                                                         matched As HashSet(Of Integer)) As List(Of (Index As Integer, Hidden As Boolean))
            Dim data = GetSheetData(part)
            Dim changes As New List(Of (Index As Integer, Hidden As Boolean))
            For Each range In {old, If(matched Is Nothing, Nothing, current)}
                If range Is Nothing Then Continue For
                Dim outline = OutlineHiddenRows(part, range.AddressStart.RowIndex + 1, range.AddressEnd.RowIndex)
                For row = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                    If range Is old AndAlso current IsNot Nothing AndAlso row > current.AddressStart.RowIndex AndAlso row <= current.AddressEnd.RowIndex Then Continue For
                    Dim hidden = outline.Contains(row) OrElse (range Is current AndAlso Not matched.Contains(row))
                    If hidden <> If(FindRow(data, row, False)?.Hidden?.Value, False) Then changes.Add((row, hidden))
                Next
            Next
            Return changes
        End Function

        Private Sub MarkAdvancedFilterChanged(part As WorksheetPart)
            _changedSheets.Add(part)
            DefinedNamesChanged()
            ResetCalculationDependencies()
        End Sub

        Private Function EvaluateAdvancedFilterRows(dataRange As ExcelRange, criteriaRange As ExcelRange, uniqueOnly As Boolean) As Integer()
            ValidateFormattingRange(dataRange)
            ValidateFormattingRange(criteriaRange)
            If dataRange.AddressStart.RowIndex = dataRange.AddressEnd.RowIndex Then Throw New ArgumentException("Expected headers and data rows.", NameOf(dataRange))
            If TableNamesEqual(dataRange.SheetName, criteriaRange.SheetName) AndAlso IntersectsRange(dataRange, criteriaRange) Then
                Throw New ArgumentException("The advanced criteria cannot overlap the source data.", NameOf(criteriaRange))
            End If
            Dim columns As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For column = dataRange.AddressStart.ColumnIndex To dataRange.AddressEnd.ColumnIndex
                Dim name = TryCast(ReadCellValue(dataRange.SheetName, dataRange.AddressStart.RowIndex, column,
                    GetCell(dataRange.SheetName, dataRange.AddressStart.RowIndex, column)), String)
                If String.IsNullOrWhiteSpace(name) OrElse columns.ContainsKey(name) Then Throw New ArgumentException("Expected distinct text source headers.", NameOf(dataRange))
                columns.Add(name, column)
            Next
            Dim predicates = CompileAdvancedFilterCriteria(dataRange, criteriaRange, columns)
            Dim seen = If(uniqueOnly, New HashSet(Of String())(New DuplicateColumnsComparer(
                StringComparer.Create(LoadOptions.FormulaEvaluationCulture, ignoreCase:=True))), Nothing)
            Dim result As New List(Of Integer)
            For row = dataRange.AddressStart.RowIndex + 1 To dataRange.AddressEnd.RowIndex
                If Not predicates.Any(Function(test) test(row)) Then Continue For
                If seen IsNot Nothing Then
                    Dim values = Enumerable.Range(dataRange.AddressStart.ColumnIndex, columns.Count).
                        Select(Function(column) LookupCellFormattedText(dataRange.SheetName, row, column)).ToArray()
                    If Not seen.Add(values) Then Continue For
                End If
                result.Add(row)
            Next
            Return result.ToArray()
        End Function

        Private Function CompileAdvancedFilterCriteria(dataRange As ExcelRange, criteria As ExcelRange,
                                                       fields As Dictionary(Of String, Integer)) As Func(Of Integer, Boolean)()
            Dim tests As New List(Of Func(Of Integer, Boolean))()
            Dim start = criteria.AddressStart
            Dim last = criteria.AddressEnd
            Dim headers = Enumerable.Range(start.ColumnIndex, last.ColumnIndex - start.ColumnIndex + 1).
                Select(Function(column) LookupCellFormattedText(criteria.SheetName, start.RowIndex, column)).ToArray()
            Dim calculation As FormulaCalculation = Nothing
            Dim tableNames As Func(Of HashSet(Of String)) = Function() WorkbookPart.WorksheetParts.SelectMany(Function(part) part.TableDefinitionParts).
                Select(Function(part) CurrentTable(part).DisplayName.Value).ToHashSet(StringComparer.OrdinalIgnoreCase)
            Dim names As HashSet(Of String) = Nothing
            For row = start.RowIndex + 1 To last.RowIndex
                Dim conditions As New List(Of Func(Of Integer, Boolean))
                For column = start.ColumnIndex To last.ColumnIndex
                    Dim cell = GetCell(criteria.SheetName, row, column)
                    If cell Is Nothing Then Continue For
                    Dim field As Integer
                    Dim known = fields.TryGetValue(If(headers(column - start.ColumnIndex), ""), field)
                    If cell.CellFormula IsNot Nothing AndAlso (Not known OrElse IsMissingFormulaResult(cell)) Then
                        EnsureCalculationEnabled()
                        If calculation Is Nothing Then calculation = New FormulaCalculation(Me)
                    End If
                    If Not known AndAlso cell.CellFormula IsNot Nothing Then
                        If names Is Nothing Then names = tableNames()
                        Dim criterion As New ExcelCell(criteria.SheetName, row, column, ExcelCell.ValueTypes.All)
                        conditions.Add(BuildAdvancedFormulaCriterion(dataRange, criterion, cell.CellFormula.Text, calculation, names))
                        Continue For
                    End If

                    Dim value = If(IsMissingFormulaResult(cell), calculation.ReadCell(criteria.SheetName, row, column),
                                   ReadCellValue(criteria.SheetName, row, column, cell))
                    If value Is Nothing OrElse (TypeOf value Is String AndAlso CStr(value).Length = 0) Then Continue For
                    If Not known Then Throw New ArgumentException("An advanced filter criterion has no matching data header.", NameOf(criteria))
                    conditions.Add(BuildAdvancedValueCriterion(dataRange.SheetName, field, value))
                Next
                Dim rowTests = conditions.ToArray()
                tests.Add(Function(rowIndex) rowTests.All(Function(test) test(rowIndex)))
            Next
            If tests.Count = 0 Then tests.Add(Function(row) True)
            Return tests.ToArray()
        End Function

        Private Function BuildAdvancedFormulaCriterion(data As ExcelRange, criterion As ExcelCell, formula As String,
                                                       calculation As FormulaCalculation, tables As HashSet(Of String)) As Func(Of Integer, Boolean)
            If Not TableNamesEqual(data.SheetName, criterion.SheetName) Then
                Throw New NotSupportedException("Formula criteria must be on the worksheet containing the source data.")
            End If
            Return Function(row)
                       Dim shift = row - data.AddressStart.RowIndex - 1
                       Dim expression = RewriteFormula(formula, criterion.SheetName, criterion.SheetName, Nothing, Nothing, False,
                           tableNames:=tables, copyRowOffset:=shift, allowSpillReferences:=True)
                       Dim result = calculation.EvaluateExpression(FormulaParser.Parse(expression), criterion)
                       If TypeOf result Is Boolean Then Return CBool(result)
                       Return TypeOf result Is Double AndAlso CDbl(result) <> 0
                   End Function
        End Function

        Private Function BuildAdvancedValueCriterion(sheet As String, field As Integer, value As Object) As Func(Of Integer, Boolean)
            If TypeOf value Is Boolean Then
                Return Function(row)
                           Dim actual = ReadCellValue(sheet, row, field, GetCell(sheet, row, field))
                           Return TypeOf actual Is Boolean AndAlso CBool(actual) = CBool(value)
                       End Function
            End If
            If TypeOf value Is FormulaError Then Return Function(row) False
            Dim operand = FormatComparisonOperand(value)
            Dim comparison = ExcelRuleOperator.Equal
            Dim prefix As Boolean = False
            If TypeOf value Is String Then
                Dim operators = {"<>", ">=", "<=", ">", "<", "="}
                Dim index = Array.FindIndex(operators, Function(symbol) operand.StartsWith(symbol, StringComparison.Ordinal))
                If index >= 0 Then
                    Dim comparisons = {ExcelRuleOperator.NotEqual, ExcelRuleOperator.GreaterThanOrEqual, ExcelRuleOperator.LessThanOrEqual,
                        ExcelRuleOperator.GreaterThan, ExcelRuleOperator.LessThan, ExcelRuleOperator.Equal}
                    comparison = comparisons(index)
                    operand = operand.Substring(operators(index).Length)
                End If
                Dim number As Double
                If Double.TryParse(operand, NumberStyles.Float, LoadOptions.FormulaEvaluationCulture, number) Then
                    operand = number.ToString("R", CultureInfo.InvariantCulture)
                Else
                    prefix = index < 0
                End If
            End If
            Dim match = BuildComparisonTest(comparison, If(prefix, operand & "*", operand))
            Return Function(row)
                       Dim actual = ReadCellValue(sheet, row, field, GetCell(sheet, row, field))
                       Return match(actual, Function() LookupCellFormattedText(sheet, row, field))
                   End Function
        End Function

    End Class

End Namespace
