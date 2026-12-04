Imports System.Globalization
Imports System.Xml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Sets worksheet AutoFilter comparisons and reapplies row visibility.</summary>
        ''' <param name="range">Filter rectangle including the header.</param>
        ''' <param name="filters">Comparison criteria by column. An empty list clears the criteria.</param>
        Public Sub SetWorksheetComparisonFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelComparisonFilter))
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                ValidateWorksheetFilterRange(range, previous)
                Dim replacement = CreateComparisonAutoFilter(range, filters, previous)
                InstallWorksheetFilter(part, range, previous, replacement)
            End Using
        End Sub

        ''' <summary>Sets Excel table AutoFilter comparisons and reapplies row visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Comparison criteria by column. An empty list clears the criteria.</param>
        Public Sub SetExcelTableComparisonFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelComparisonFilter))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim range = TableFilterRange(sheetName, table)
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                Dim replacement = CreateComparisonAutoFilter(range, filters, previous)
                InstallTableFilter(part, tablePart, table, range, previous, replacement)
            End Using
        End Sub

        ''' <summary>Reads stored custom comparison criteria for a worksheet or Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Table name, or null to inspect the worksheet filter.</param>
        ''' <returns>Supported custom criteria. Operands are returned as their stored Excel text.</returns>
        Public Function GetComparisonFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelComparisonFilter)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim stored = If(tableName Is Nothing, part.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(part, tableName)).GetFirstChild(Of AutoFilter)())
                Dim criteria As New List(Of ExcelComparisonFilter)
                If stored Is Nothing Then Return criteria.AsReadOnly()
                For Each column In stored.Elements(Of FilterColumn)()
                    If column.GetFirstChild(Of CustomFilters)() IsNot Nothing Then criteria.Add(ReadComparisonFilter(column))
                Next
                Return criteria.AsReadOnly()
            End Using
        End Function

        Private Function CreateComparisonAutoFilter(range As ExcelRange, filters As IReadOnlyList(Of ExcelComparisonFilter), previous As AutoFilter) As AutoFilter
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
            Dim fields As New HashSet(Of Integer)
            Dim result As New AutoFilter With {.Reference = WorksheetRuleAddress(range)}
            For Each condition In filters.OrderBy(Function(item) If(item?.ColumnIndex, -1))
                If condition Is Nothing OrElse condition.ColumnIndex < 0 OrElse condition.ColumnIndex >= width OrElse Not fields.Add(condition.ColumnIndex) Then
                    Throw New ArgumentException("Expected distinct comparison fields within the filter range.", NameOf(filters))
                End If
                Dim criteria As New CustomFilters(New CustomFilter With {
                    .Operator = StoredComparisonOperator(condition.Comparison), .Val = EncodeText(FormatComparisonOperand(condition.Value))
                })
                If condition.SecondComparison.HasValue Then
                    criteria.And = condition.RequireBoth
                    criteria.AppendChild(New CustomFilter With {
                        .Operator = StoredComparisonOperator(condition.SecondComparison.Value), .Val = EncodeText(FormatComparisonOperand(condition.SecondValue))
                    })
                End If
                result.AppendChild(New FilterColumn(criteria) With {.ColumnId = CUInt(condition.ColumnIndex)})
            Next
            Dim sort = previous?.GetFirstChild(Of SortState)()
            If sort IsNot Nothing Then result.AppendChild(sort.CloneNode(True))
            Return result
        End Function

        Private Shared Function ReadComparisonFilter(column As FilterColumn) As ExcelComparisonFilter
            Dim custom = column.GetFirstChild(Of CustomFilters)()
            Dim conditions = custom?.Elements(Of CustomFilter)().ToArray()
            If column.ColumnId Is Nothing OrElse conditions Is Nothing OrElse conditions.Length < 1 OrElse conditions.Length > 2 OrElse
               conditions.Any(Function(item) item.Val Is Nothing) Then Throw New NotSupportedException("Expected one or two valid custom AutoFilter operands.")
            Dim first = conditions(0)
            Dim second = conditions.ElementAtOrDefault(1)
            Return New ExcelComparisonFilter(CInt(column.ColumnId.Value), ReadComparisonOperator(first.Operator), DecodeText(first.Val.Value),
                If(second Is Nothing, Nothing, CType(ReadComparisonOperator(second.Operator), ExcelRuleOperator?)),
                If(second Is Nothing, Nothing, DecodeText(second.Val.Value)), If(custom.And?.Value, False))
        End Function

        Private Shared Function StoredComparisonOperator(comparison As ExcelRuleOperator) As FilterOperatorValues
            Select Case comparison
                Case ExcelRuleOperator.Equal : Return FilterOperatorValues.Equal
                Case ExcelRuleOperator.NotEqual : Return FilterOperatorValues.NotEqual
                Case ExcelRuleOperator.LessThan : Return FilterOperatorValues.LessThan
                Case ExcelRuleOperator.LessThanOrEqual : Return FilterOperatorValues.LessThanOrEqual
                Case ExcelRuleOperator.GreaterThan : Return FilterOperatorValues.GreaterThan
                Case ExcelRuleOperator.GreaterThanOrEqual : Return FilterOperatorValues.GreaterThanOrEqual
                Case Else : Throw New ArgumentOutOfRangeException(NameOf(comparison), "Use two explicit conditions for a between comparison.")
            End Select
        End Function

        Private Shared Function ReadComparisonOperator(value As DocumentFormat.OpenXml.EnumValue(Of FilterOperatorValues)) As ExcelRuleOperator
            Dim kind = If(value?.Value, FilterOperatorValues.Equal)
            If kind = FilterOperatorValues.Equal Then Return ExcelRuleOperator.Equal
            If kind = FilterOperatorValues.NotEqual Then Return ExcelRuleOperator.NotEqual
            If kind = FilterOperatorValues.LessThan Then Return ExcelRuleOperator.LessThan
            If kind = FilterOperatorValues.LessThanOrEqual Then Return ExcelRuleOperator.LessThanOrEqual
            If kind = FilterOperatorValues.GreaterThan Then Return ExcelRuleOperator.GreaterThan
            If kind = FilterOperatorValues.GreaterThanOrEqual Then Return ExcelRuleOperator.GreaterThanOrEqual
            Throw New NotSupportedException("Unsupported custom AutoFilter comparison.")
        End Function

        Private Function FormatComparisonOperand(value As Object) As String
            If TypeOf value Is String Then Return XmlConvert.VerifyXmlChars(CStr(value))
            If TypeOf value Is DateTime Then Return ComparisonDateSerial(DirectCast(value, DateTime)).ToString("R", CultureInfo.InvariantCulture)
            Select Case Convert.GetTypeCode(value)
                Case TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32,
                     TypeCode.Int64, TypeCode.UInt64, TypeCode.Single, TypeCode.Double, TypeCode.Decimal
                    If value.GetType().IsEnum Then Throw New ArgumentException("Expected a text, numeric or date operand.", NameOf(value))
                    Dim number = Convert.ToDouble(value, CultureInfo.InvariantCulture)
                    If Not Double.IsNaN(number) AndAlso Not Double.IsInfinity(number) Then Return number.ToString("R", CultureInfo.InvariantCulture)
            End Select
            Throw New ArgumentException("Expected text, a finite number or a date.", NameOf(value))
        End Function

        Private Function ComparisonDateSerial(value As DateTime) As Double
            Dim offset = If(If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False), 1462,
                If(value < New DateTime(1900, 3, 1), 1, 0))
            Return value.ToOADate() - offset
        End Function

        Private Function BuildFilterRowPredicate(range As ExcelRange, filter As AutoFilter, Optional refreshThresholds As Boolean = False,
                                                 Optional referenceDate As DateTime? = Nothing, Optional candidateStyles As Stylesheet = Nothing) As Func(Of Integer, Boolean)
            Dim today = If(referenceDate, DateTime.Today).Date
            Dim tests As New List(Of Func(Of Integer, Boolean))
            For Each column In If(filter?.Elements(Of FilterColumn)(), Enumerable.Empty(Of FilterColumn)())
                If Not column.HasChildren Then Continue For
                Dim custom = column.GetFirstChild(Of CustomFilters)()
                If column.ColumnId Is Nothing OrElse column.ColumnId.Value > CUInt(range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex) Then
                    Throw New NotSupportedException("The saved AutoFilter field lies outside the filter range.")
                End If
                If column.Top10 IsNot Nothing Then
                    tests.Add(BuildTopFilterTest(range, column, refreshThresholds))
                ElseIf column.GetFirstChild(Of DynamicFilter)() IsNot Nothing Then
                    tests.Add(BuildDynamicFilterTest(range, column, refreshThresholds, today))
                ElseIf IsVisualFilterColumn(column) Then
                    tests.Add(BuildVisualFilterTest(range, column, If(candidateStyles, CurrentStyles)))
                ElseIf IsDateGroupFilterColumn(column) Then
                    tests.Add(BuildDateGroupFilterTest(range, column))
                ElseIf custom Is Nothing Then
                    Dim standalone As New AutoFilter(column.CloneNode(True))
                    Dim values = PrepareFilterLookups(ReadValueFilterCriteria(standalone))
                    tests.Add(Function(row) ValueFiltersMatch(range, row, values))
                Else
                    Dim condition = ReadComparisonFilter(column)
                    Dim first = BuildComparisonTest(condition.Comparison, CStr(condition.Value))
                    Dim second = If(condition.SecondComparison.HasValue,
                        BuildComparisonTest(condition.SecondComparison.Value, CStr(condition.SecondValue)), Nothing)
                    tests.Add(Function(row)
                                  Dim field = range.AddressStart.ColumnIndex + condition.ColumnIndex
                                  Dim source = GetCell(range.SheetName, row, field)
                                  Dim actual = ReadCellValue(range.SheetName, row, field, source)
                                  Dim text = Function() LookupCellFormattedText(range.SheetName, row, field)
                                  Dim matched = first(actual, text)
                                  If second Is Nothing Then Return matched
                                  Return If(condition.RequireBoth, matched AndAlso second(actual, text), matched OrElse second(actual, text))
                              End Function)
                End If
            Next
            Return Function(rowIndex) tests.All(Function(test) test(rowIndex))
        End Function

        Private Function BuildComparisonTest(comparison As ExcelRuleOperator, operand As String) As Func(Of Object, Func(Of String), Boolean)
            Dim number As Double
            If Double.TryParse(operand, NumberStyles.Float, CultureInfo.InvariantCulture, number) AndAlso
               Not Double.IsNaN(number) AndAlso Not Double.IsInfinity(number) Then
                Return Function(actual, formatted)
                           If TypeOf actual Is DateTime Then actual = ComparisonDateSerial(DirectCast(actual, DateTime))
                           If Not TypeOf actual Is Double Then Return comparison = ExcelRuleOperator.NotEqual AndAlso actual IsNot Nothing
                           Return CompareFilterResult(CDbl(actual).CompareTo(number), comparison)
                       End Function
            End If
            If (comparison = ExcelRuleOperator.Equal OrElse comparison = ExcelRuleOperator.NotEqual) AndAlso operand.IndexOfAny({"*"c, "?"c, "~"c}) >= 0 Then
                Dim matcher = RangeSearchPattern(operand, whole:=True, matchCase:=False, wildcards:=True)
                Return Function(actual, formatted) matcher.IsMatch(If(formatted(), "")) = (comparison = ExcelRuleOperator.Equal)
            End If
            Dim comparer = StringComparer.Create(LoadOptions.FormulaEvaluationCulture, ignoreCase:=True)
            Return Function(actual, formatted) CompareFilterResult(comparer.Compare(If(formatted(), ""), operand), comparison)
        End Function

        Private Shared Function CompareFilterResult(order As Integer, comparison As ExcelRuleOperator) As Boolean
            Select Case comparison
                Case ExcelRuleOperator.Equal : Return order = 0
                Case ExcelRuleOperator.NotEqual : Return order <> 0
                Case ExcelRuleOperator.LessThan : Return order < 0
                Case ExcelRuleOperator.LessThanOrEqual : Return order <= 0
                Case ExcelRuleOperator.GreaterThan : Return order > 0
                Case ExcelRuleOperator.GreaterThanOrEqual : Return order >= 0
                Case Else : Throw New InvalidOperationException("Unsupported AutoFilter operator.")
            End Select
        End Function

    End Class

End Namespace
