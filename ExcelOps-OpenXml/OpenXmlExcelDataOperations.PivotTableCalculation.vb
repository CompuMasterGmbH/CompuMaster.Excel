Imports System.Globalization
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function BuildPivotReport(name As String, source As ExcelRange, sourceName As String, target As ExcelCell,
                                          layout As ExcelPivotTableLayout, mode As FormulaCalculationMode,
                                          Optional sourceOwner As OpenXmlExcelDataOperations = Nothing) As PivotReport
            If layout Is Nothing Then Throw New ArgumentNullException(NameOf(layout))
            If Not [Enum].IsDefined(GetType(ExcelPivotAggregation), layout.Aggregation) OrElse
                Not [Enum].IsDefined(GetType(ExcelPivotRowLayout), layout.RowLayout) Then Throw New ArgumentOutOfRangeException(NameOf(layout))
            If Not [Enum].IsDefined(GetType(FormulaCalculationMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
            Dim first = source.AddressStart
            Dim last = source.AddressEnd
            sourceOwner = If(sourceOwner, Me)
            Dim worksheet = sourceOwner.GetWorksheetPart(source.SheetName)
            Dim storedHeaders As String() = Nothing
            If sourceName IsNot Nothing Then
                Dim table = sourceOwner.CurrentTable(sourceOwner.FindTableForFiltering(worksheet, sourceName))
                If If(table.HeaderRowCount?.Value, 1UI) = 0UI Then
                    storedHeaders = table.TableColumns?.Elements(Of TableColumn)().Select(Function(column) DecodeText(column.Name?.Value)).ToArray()
                    If storedHeaders Is Nothing OrElse storedHeaders.Length <> last.ColumnIndex - first.ColumnIndex + 1 Then
                        Throw New IO.InvalidDataException("The headerless table has invalid column names.")
                    End If
                End If
            End If
            Dim offset = If(storedHeaders Is Nothing, 0, 1)
            Dim dataRows = CLng(last.RowIndex - first.RowIndex) + offset
            If dataRows < 1 Then Throw New ArgumentException("Expected headers and at least one source row.", NameOf(source))
            Dim fieldCount = last.ColumnIndex - first.ColumnIndex + 1
            ValidatePivotSourceSize(dataRows, fieldCount)
            Dim sharedStrings = sourceOwner.WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ToArray()
            Dim values(CInt(dataRows), fieldCount - 1) As Object
            If storedHeaders IsNot Nothing Then
                For column = 0 To storedHeaders.Length - 1
                    values(0, column) = storedHeaders(column)
                Next
            End If
            Dim dateCounts(fieldCount - 1) As Integer
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            Dim sourceDate1904 = If(sourceOwner.WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            Dim dateStyles As New Dictionary(Of UInteger, Boolean)
            Dim cells = EnumerateWorksheetCells(GetSheetData(worksheet)).
                Where(Function(item) CellIsInRange(item.RowIndex, item.ColumnIndex, source)).ToArray()
            For Each item In cells
                Dim cell = item.Value
                If IsMissingFormulaResult(cell) Then
                    sourceOwner.LookupCellValueAsObject(source.SheetName, item.RowIndex, item.ColumnIndex, mode)
                    cell = sourceOwner.GetCell(source.SheetName, item.RowIndex, item.ColumnIndex)
                End If
                Dim value = sourceOwner.ReadCellValue(source.SheetName, item.RowIndex, item.ColumnIndex, cell, sharedStrings)
                If TypeOf value Is Double Then
                    Dim serial = CDbl(value)
                    If serial >= If(sourceDate1904, 0.0, 1.0) AndAlso serial < If(sourceDate1904, 2957004.0, 2958466.0) AndAlso
                        (sourceDate1904 OrElse serial < 60 OrElse serial >= 61) Then
                        Dim index = WorksheetCellStyleIndex(worksheet.Worksheet, TryCast(cell.Parent, Row), cell, item.ColumnIndex)
                        Dim isDate As Boolean
                        If Not dateStyles.TryGetValue(index, isDate) Then
                            isDate = IsCalendarNumberFormat(NumberFormatCode(sourceOwner.CurrentStyles, index))
                            dateStyles.Add(index, isDate)
                        End If
                        If isDate Then
                            If sourceDate1904 <> date1904 Then
                                value = If(date1904, serial - 1462 + If(serial < 60, 1, 0), serial + 1462)
                            End If
                            If item.RowIndex - first.RowIndex + offset > 0 Then dateCounts(item.ColumnIndex - first.ColumnIndex) += 1
                        End If
                    End If
                End If
                If TypeOf value Is DateTime Then
                    Dim day = DirectCast(value, DateTime)
                    If item.RowIndex - first.RowIndex + offset > 0 AndAlso (date1904 OrElse day >= New DateTime(1900, 1, 1)) Then
                        dateCounts(item.ColumnIndex - first.ColumnIndex) += 1
                    End If
                    value = PivotDateSerial(day, date1904) + day.TimeOfDay.TotalDays
                End If
                values(item.RowIndex - first.RowIndex + offset, item.ColumnIndex - first.ColumnIndex) = value
            Next

            Return BuildPivotReportFromValues(name, source, sourceName, target, layout, values, dateCounts, date1904)
        End Function

        Private Sub ValidatePivotSourceSize(dataRows As Long, fieldCount As Integer)
            Dim minimumCacheLength = dataRows * (7L + 4L * fieldCount)
            Dim partLimit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
            If minimumCacheLength > partLimit OrElse (dataRows + 1) * fieldCount > Integer.MaxValue Then
                Throw New IO.InvalidDataException("The PivotTable source cannot fit within the Open XML cache part limits.")
            End If
        End Sub

        Private Function BuildPivotReportFromValues(name As String, source As ExcelRange, sourceName As String, target As ExcelCell,
                                                    layout As ExcelPivotTableLayout, values As Object(,), dateCounts As Integer(),
                                                    date1904 As Boolean) As PivotReport
            Dim dataRows = values.GetUpperBound(0)
            Dim fieldCount = values.GetLength(1)
            Dim fields(values.GetUpperBound(1)) As String
            Dim headers As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For column = 0 To fields.Length - 1
                Dim caption = TryCast(values(0, column), String)
                If String.IsNullOrWhiteSpace(caption) OrElse caption.Length > 255 OrElse Not headers.Add(caption) Then
                    Throw New ArgumentException("PivotTable headers must be distinct, nonempty text values of up to 255 characters.", NameOf(source))
                End If
                fields(column) = caption
            Next
            Dim dateGroups = PreparePivotDateGroups(layout, fields, values)
            For Each grouped In If(layout.DateGroups, Array.Empty(Of ExcelPivotDateGroup)())
                headers.Add(grouped.Field)
            Next
            Dim manualGroups = PreparePivotItemGroups(layout, fieldCount, dateGroups, fields, values)
            For Each grouped In manualGroups.Fields.Keys
                headers.Add(fields(grouped))
            Next
            Dim numberGroups = PreparePivotNumberGroups(layout, fieldCount, dateGroups, manualGroups, fields, values)
            Dim calculatedFields = PreparePivotCalculatedFields(layout, fieldCount, dateGroups, fields)
            For Each definition In If(layout.CalculatedFields, Array.Empty(Of ExcelPivotCalculatedField)())
                headers.Add(definition.Name)
            Next
            ValidatePivotCaption(layout.RowCaption, NameOf(layout.RowCaption))
            ValidatePivotCaption(layout.ColumnCaption, NameOf(layout.ColumnCaption))
            ValidatePivotCaption(layout.TotalCaption, NameOf(layout.TotalCaption))
            If layout.StyleName IsNot Nothing Then ValidatePivotCaption(layout.StyleName, NameOf(layout.StyleName))

            Dim rowFields = layout.RowFields.Select(Function(field) PivotFieldIndex(fields, field)).ToArray()
            Dim columnFields = layout.ColumnFields.Select(Function(field) PivotFieldIndex(fields, field)).ToArray()
            Dim filters = If(layout.ReportFilters?.ToArray(), Array.Empty(Of ExcelPivotReportFilter)())
            If filters.Any(Function(filter) filter Is Nothing) Then Throw New ArgumentException("Expected a report filter.", NameOf(layout))
            Dim filterFields = filters.Select(Function(filter) PivotFieldIndex(fields, filter.Field)).ToArray()
            Dim axes = rowFields.Concat(columnFields).Concat(filterFields).ToArray()
            If axes.Length <> axes.Distinct().Count() Then Throw New ArgumentException("Each field can appear on only one axis.", NameOf(layout))
            If axes.Any(Function(field) calculatedFields.ContainsKey(field)) Then Throw UnsupportedOperation("Placing a calculated PivotTable field on an axis")
            Dim captions As New HashSet(Of String)(headers, StringComparer.OrdinalIgnoreCase)
            Dim measures = layout.ValueFields.Select(
                Function(item)
                    If Not [Enum].IsDefined(GetType(ExcelPivotAggregation), item.Aggregation) OrElse
                        Not [Enum].IsDefined(GetType(ExcelPivotValueDisplay), item.Display) Then Throw New ArgumentOutOfRangeException(NameOf(layout))
                    Dim field = PivotFieldIndex(fields, item.Field)
                    If manualGroups.Fields.ContainsKey(field) Then Throw UnsupportedOperation("Using a grouped PivotTable item as a measure")
                    If calculatedFields.ContainsKey(field) AndAlso item.Aggregation <> ExcelPivotAggregation.Sum Then
                        Throw UnsupportedOperation("Using a non-sum aggregate for a calculated PivotTable field")
                    End If
                    Dim caption = If(item.Caption, PivotAggregationCaption(item.Aggregation) & " of " & fields(field))
                    ValidatePivotCaption(caption, NameOf(item.Caption))
                    If Not captions.Add(caption) Then Throw New ArgumentException("The value captions must be unique and distinct from source headers.", NameOf(layout))
                    Dim baseField = -1
                    If item.Display = ExcelPivotValueDisplay.RunningTotal OrElse item.Display = ExcelPivotValueDisplay.DifferenceFromPrevious Then
                        baseField = PivotFieldIndex(fields, item.BaseField)
                        If Not (rowFields.Length = 1 AndAlso Array.IndexOf(rowFields, baseField) = 0) AndAlso
                            Not (columnFields.Length = 1 AndAlso Array.IndexOf(columnFields, baseField) = 0) Then
                            Throw UnsupportedOperation("Using a nested field for the base of a PivotTable calculation")
                        End If
                    End If
                    Return New PivotMeasure With {.Field = field, .Caption = caption, .Aggregation = item.Aggregation, .Display = item.Display, .BaseField = baseField}
                End Function).ToArray()
            Dim culture = LoadOptions.FormulaEvaluationCulture.CompareInfo
            Dim axisFields = New HashSet(Of Integer)(rowFields.Concat(columnFields))
            Dim descending = New HashSet(Of Integer)(If(layout.DescendingFields, Array.Empty(Of String)()).
                Select(Function(field) PivotFieldIndex(fields, field)))
            If Not descending.IsSubsetOf(axisFields) Then Throw New ArgumentException("Only a row or column field can be sorted.", NameOf(layout))
            If axes.Any(Function(field) dateGroups.Sources.ContainsKey(field)) OrElse measures.Any(
                Function(item) dateGroups.Sources.ContainsKey(item.Field) OrElse dateGroups.Fields.ContainsKey(item.Field)) Then
                Throw UnsupportedOperation("Placing a grouped date source or calendar group in the values area or the raw date on an axis")
            End If
            Dim items = axes.ToDictionary(Function(field) field,
                Function(field)
                    If dateGroups.Fields.ContainsKey(field) Then Return New PivotAxis(dateGroups.Fields(field).Labels, descending.Contains(field))
                    If numberGroups.ContainsKey(field) Then Return New PivotAxis(numberGroups(field).Labels, descending.Contains(field))
                    Return New PivotAxis(values, field, culture, manualGroups.AdditionalItems(field), descending:=descending.Contains(field))
                End Function)
            Dim selections As New List(Of PivotFilter)
            For index = 0 To filters.Length - 1
                Dim field = filterFields(index)
                Dim isLabelGroup = dateGroups.Fields.ContainsKey(field) OrElse numberGroups.ContainsKey(field)
                Dim selected = filters(index).SelectedValues.Select(Function(value) NormalizePivotFilterValue(value, isLabelGroup)).ToArray()
                Dim axis = If(selected.Length = 0 OrElse isLabelGroup OrElse manualGroups.HasField(field),
                    items(field), New PivotAxis(values, field, culture, selected))
                items(field) = axis
                selections.Add(New PivotFilter With {.Field = field, .Selection = New HashSet(Of Integer)(selected.Select(AddressOf axis.IndexOf))})
            Next

            Dim visibleItems As New Dictionary(Of Integer, PivotFilter)
            For Each filter In If(layout.AxisFilters, Array.Empty(Of ExcelPivotReportFilter)())
                If filter Is Nothing Then Throw New ArgumentException("Expected a visible item selection.", NameOf(layout))
                Dim field = PivotFieldIndex(fields, filter.Field)
                If Not axisFields.Contains(field) OrElse visibleItems.ContainsKey(field) Then
                    Throw New ArgumentException("Supply only one visible item selection per row or column field.", NameOf(layout))
                End If
                If filter.SelectedValues.Count = 0 Then Continue For
                Dim isLabelGroup = dateGroups.Fields.ContainsKey(field) OrElse numberGroups.ContainsKey(field)
                Dim selected = filter.SelectedValues.Select(Function(value) NormalizePivotFilterValue(value, isLabelGroup)).ToArray()
                Dim axis = If(isLabelGroup OrElse manualGroups.HasField(field),
                    items(field), New PivotAxis(values, field, culture, selected, descending.Contains(field)))
                items(field) = axis
                visibleItems.Add(field, New PivotFilter With {.Field = field, .Selection = New HashSet(Of Integer)(selected.Select(AddressOf axis.IndexOf))})
            Next

            Dim nativeDateFields = Enumerable.Range(0, fieldCount).Where(
                Function(field) dateCounts(field) = dataRows AndAlso Not items.ContainsKey(field) AndAlso
                    Not dateGroups.Sources.ContainsKey(field) AndAlso Not manualGroups.HasField(field) AndAlso Not numberGroups.ContainsKey(field) AndAlso Not measures.Any(Function(measure) measure.Field = field)).
                ToDictionary(Function(field) field, Function(field) New PivotAxis(values, field, culture))
            Dim report As New PivotReport With {.Name = name, .Source = source, .SourceName = sourceName, .Values = values,
                .NativeDateFields = nativeDateFields, .Date1904 = date1904,
                .Fields = fields, .Target = target, .Layout = layout, .RowFields = rowFields, .ColumnFields = columnFields,
                .Measures = measures, .Axes = items, .Filters = selections.ToArray(), .VisibleItems = visibleItems, .DescendingFields = descending,
                .DateGroups = dateGroups, .ItemGroups = manualGroups, .NumberGroups = numberGroups, .SourceFieldCount = fieldCount, .CalculatedFields = calculatedFields,
                .Calculation = If(calculatedFields.Count > 0, New FormulaCalculation(Me), Nothing)}
            Dim dependencies = calculatedFields.Values.SelectMany(Function(item) item.Dependencies).Distinct().ToArray()
            report.CalculatedItems = PreparePivotCalculatedItems(report, culture)
            report.DateFilters = If(layout.DateFilters, Array.Empty(Of ExcelPivotDateFilter)()).Select(
                Function(filter)
                    If filter Is Nothing Then Throw New ArgumentException("Expected a date filter.", NameOf(layout))
                    Dim field = PivotFieldIndex(fields, filter.Field)
                    If field >= fieldCount Then Throw New ArgumentException("A date filter must target an original source field.", NameOf(layout))
                    If numberGroups.ContainsKey(field) Then Throw UnsupportedOperation("Using a date filter on a number-grouped PivotTable field")
                    Return New PivotDateSelection With {.Field = field, .Start = PivotDateSerial(filter.StartDate, date1904),
                        .Finish = PivotDateSerial(filter.EndDate, date1904), .Date1904 = date1904}
                End Function).ToArray()
            Dim activeSelections = report.Filters.Concat(visibleItems.Values).Where(Function(filter) filter.Selection.Count > 0).ToArray()
            Dim included = Enumerable.Range(1, values.GetUpperBound(0)).Where(
                Function(row) activeSelections.All(Function(filter) filter.Selection.Contains(items(filter.Field).IndexOf(values(row, filter.Field)))) AndAlso
                    report.DateFilters.All(Function(filter) PivotDateInRange(values(row, filter.Field), filter))).ToArray()
            report.ValueFilters = If(layout.ValueFilters, Array.Empty(Of ExcelPivotValueFilter)()).Select(
                Function(filter)
                    If filter Is Nothing Then Throw New ArgumentException("Expected a value filter.", NameOf(layout))
                    Dim field = PivotFieldIndex(fields, filter.Field)
                    Dim measure = Array.FindIndex(measures, Function(item) String.Equals(item.Caption, filter.ValueCaption, StringComparison.OrdinalIgnoreCase))
                    If Not axisFields.Contains(field) OrElse measure < 0 Then
                        Throw New ArgumentException("A value filter requires a row or column field and a displayed value caption.", NameOf(layout))
                    End If
                    If calculatedFields.ContainsKey(measures(measure).Field) Then Throw UnsupportedOperation("Filtering PivotTable groups by a calculated field")
                    Return New PivotValueFilter With {.Field = field, .Measure = measure, .Rule = filter}
                End Function).ToArray()
            Dim rowPath(rowFields.Length - 1) As Integer
            Dim columnPath(columnFields.Length - 1) As Integer
            If report.ValueFilters.Length > 0 Then
                Dim rowRecords = included
                Dim columnRecords = included
                For Each filter In report.ValueFilters
                    If rowFields.Contains(filter.Field) Then
                        rowRecords = FilterPivotRowsByValue(report, rowRecords, filter)
                    Else
                        columnRecords = FilterPivotRowsByValue(report, columnRecords, filter)
                    End If
                    included = FilterPivotRowsByValue(report, included, filter)
                Next
                For Each row In rowRecords
                    FillPivotPath(report, row, rowFields, rowPath)
                    report.AllRows.AddPath(rowPath)
                Next
                For Each row In columnRecords
                    FillPivotPath(report, row, columnFields, columnPath)
                    report.AllColumns.AddPath(columnPath)
                Next
            End If
            For Each row In included
                FillPivotPath(report, row, rowFields, rowPath)
                FillPivotPath(report, row, columnFields, columnPath)
                Dim rowBands = report.AllRows.AddPath(rowPath)
                Dim columnBands = report.AllColumns.AddPath(columnPath)
                For Each rowBand In rowBands
                    For Each columnBand In columnBands
                        For Each field In dependencies
                            AddPivotResult(report.RawTotals, rowBand, columnBand, field, PivotRawSourceValue(report, row, field))
                        Next
                        For measureIndex = 0 To measures.Length - 1
                            Dim field = measures(measureIndex).Field
                            AddPivotResult(report.Results, rowBand, columnBand, measureIndex,
                                If(calculatedFields.ContainsKey(field), Nothing, PivotRawSourceValue(report, row, field)))
                        Next
                    Next
                Next
            Next
            ApplyPivotCalculatedItems(report, dependencies)
            report.RowBands = report.AllRows.GetReportBands(rowFields, items, layout.ShowRowSubtotals,
                layout.ShowGrandTotalRow, subtotalFirst:=Not layout.TabularRows)
            report.ColumnBands = report.AllColumns.GetReportBands(columnFields, items, layout.ShowColumnSubtotals,
                layout.ShowGrandTotalColumns, subtotalFirst:=False)
            If report.ColumnBands.Length = 0 Then report.ColumnBands = {report.AllColumns.Root}
            Dim finalRow = target.RowIndex + report.FirstDataRow + report.RowBands.Length - 1
            Dim finalColumn = CLng(target.ColumnIndex) + report.FirstDataColumn + CLng(report.ColumnBands.Length) * measures.Length - 1
            ValidateCoordinates(finalRow, CInt(finalColumn))
            report.Bounds = New ExcelRange(target, New ExcelCell(target.SheetName, finalRow, CInt(finalColumn), ExcelCell.ValueTypes.All))
            Return report
        End Function

        Private Shared Sub FillPivotPath(report As PivotReport, row As Integer, fields As Integer(), path As Integer())
            For depth = 0 To fields.Length - 1
                Dim field = fields(depth)
                path(depth) = report.Axes(field).IndexOf(report.Values(row, field))
            Next
        End Sub

        Private Shared Function FilterPivotRowsByValue(report As PivotReport, included As Integer(), filter As PivotValueFilter) As Integer()
            Dim fields = If(report.RowFields.Contains(filter.Field), report.RowFields, report.ColumnFields)
            Dim parents = fields.TakeWhile(Function(field) field <> filter.Field).ToArray()
            If parents.Length = 0 Then Return FilterPivotPartitionByValue(report, included, filter)

            Dim hierarchy As New PivotHierarchy()
            Dim partitions As New Dictionary(Of PivotBand, List(Of Integer))
            Dim path(parents.Length - 1) As Integer
            For Each row In included
                FillPivotPath(report, row, parents, path)
                Dim parent = hierarchy.AddPath(path)(parents.Length)
                Dim members As List(Of Integer) = Nothing
                If Not partitions.TryGetValue(parent, members) Then
                    members = New List(Of Integer)
                    partitions.Add(parent, members)
                End If
                members.Add(row)
            Next
            Dim selected As New HashSet(Of Integer)(partitions.Values.SelectMany(
                Function(rows) FilterPivotPartitionByValue(report, rows, filter)))
            Return included.Where(Function(row) selected.Contains(row)).ToArray()
        End Function

        Private Shared Function FilterPivotPartitionByValue(report As PivotReport, included As IEnumerable(Of Integer),
                                                            filter As PivotValueFilter) As Integer()
            Dim axis = report.Axes(filter.Field)
            Dim measure = report.Measures(filter.Measure)
            Dim groups As New Dictionary(Of Integer, PivotAggregate)
            For Each row In included
                Dim key = axis.IndexOf(report.Values(row, filter.Field))
                Dim result As PivotAggregate = Nothing
                If Not groups.TryGetValue(key, result) Then
                    result = New PivotAggregate()
                    groups.Add(key, result)
                End If
                result.Add(PivotRawSourceValue(report, row, measure.Field))
            Next
            Dim ranked = groups.Select(Function(entry) (Key:=entry.Key, Value:=entry.Value.Value(measure.Aggregation))).
                Where(Function(item) Not TypeOf item.Value Is FormulaError)
            Dim rule = filter.Rule
            Dim selected As HashSet(Of Integer)
            If rule.Comparison.HasValue Then
                selected = New HashSet(Of Integer)(ranked.Where(Function(item) MatchesPivotValue(CDbl(item.Value), rule)).
                    Select(Function(item) item.Key))
            Else
                Dim ordered = If(rule.TakeLowest, ranked.OrderBy(Function(item) CDbl(item.Value)),
                    ranked.OrderByDescending(Function(item) CDbl(item.Value))).ToArray()
                If rule.Ranking.HasValue Then
                    selected = SelectCumulativePivotGroups(ordered, rule)
                Else
                    If ordered.Length <= rule.Count Then Return included.ToArray()
                    Dim threshold = CDbl(ordered(rule.Count - 1).Value)
                    selected = New HashSet(Of Integer)(ordered.TakeWhile(
                        Function(item) If(rule.TakeLowest, CDbl(item.Value) <= threshold, CDbl(item.Value) >= threshold)).Select(Function(item) item.Key))
                End If
            End If
            Return included.Where(Function(row) selected.Contains(axis.IndexOf(report.Values(row, filter.Field)))).ToArray()
        End Function

        Private Shared Function SelectCumulativePivotGroups(ordered As (Key As Integer, Value As Object)(),
                                                           rule As ExcelPivotValueFilter) As HashSet(Of Integer)
            Dim selected As New HashSet(Of Integer)
            Dim target = rule.Value
            Dim sign = 1
            If target > 0 AndAlso rule.Ranking.Value = ExcelPivotRanking.Percent Then
                Dim total = ordered.Sum(Function(item) CDbl(item.Value))
                If total = 0 Then Return New HashSet(Of Integer)(ordered.Select(Function(item) item.Key))
                If total < 0 Then sign = -1
                target = System.Math.Abs(total) * (target / 100)
            End If
            Dim accumulated = 0.0
            For Each item In ordered
                selected.Add(item.Key)
                accumulated += CDbl(item.Value) * sign
                If target = 0 OrElse accumulated >= target Then Exit For
            Next
            Return selected
        End Function

        Private Shared Function MatchesPivotValue(value As Double, filter As ExcelPivotValueFilter) As Boolean
            Select Case filter.Comparison.Value
                Case ExcelRuleOperator.Equal : Return value = filter.Value
                Case ExcelRuleOperator.NotEqual : Return value <> filter.Value
                Case ExcelRuleOperator.LessThan : Return value < filter.Value
                Case ExcelRuleOperator.LessThanOrEqual : Return value <= filter.Value
                Case ExcelRuleOperator.GreaterThan : Return value > filter.Value
                Case ExcelRuleOperator.GreaterThanOrEqual : Return value >= filter.Value
                Case ExcelRuleOperator.Between : Return value >= filter.Value AndAlso value <= filter.UpperValue.Value
                Case ExcelRuleOperator.NotBetween : Return value < filter.Value OrElse value > filter.UpperValue.Value
                Case Else : Throw New ArgumentOutOfRangeException(NameOf(filter))
            End Select
        End Function

        Private Shared Function NormalizePivotFilterValue(value As Object, isCalendarGroup As Boolean) As Object
            If isCalendarGroup Then Return Convert.ToString(value, CultureInfo.InvariantCulture)
            Select Case Convert.GetTypeCode(value)
                Case TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16, TypeCode.Int32, TypeCode.UInt32,
                    TypeCode.Int64, TypeCode.UInt64, TypeCode.Single, TypeCode.Decimal
                    Return Convert.ToDouble(value, CultureInfo.InvariantCulture)
                Case Else
                    Return value
            End Select
        End Function

        Private Shared Function PivotFieldIndex(fields As String(), name As String) As Integer
            Dim index = Array.FindIndex(fields, Function(field) String.Equals(field, name, StringComparison.OrdinalIgnoreCase))
            If index < 0 Then Throw New ArgumentException("The source does not contain the PivotTable field '" & name & "'.", NameOf(name))
            Return index
        End Function

        Private Shared Sub ValidatePivotCaption(caption As String, parameterName As String)
            If String.IsNullOrWhiteSpace(caption) OrElse caption.Length > 255 Then
                Throw New ArgumentException("Expected a nonempty caption of up to 255 characters.", parameterName)
            End If
        End Sub

        Private Shared Function PivotAggregationCaption(aggregation As ExcelPivotAggregation) As String
            Select Case aggregation
                Case ExcelPivotAggregation.CountNumbers : Return "Count Numbers"
                Case ExcelPivotAggregation.Minimum : Return "Min"
                Case ExcelPivotAggregation.Maximum : Return "Max"
                Case Else : Return aggregation.ToString()
            End Select
        End Function

        Private Shared Sub AddPivotResult(results As Dictionary(Of (Row As PivotBand, Column As PivotBand, Measure As Integer), PivotAggregate),
                                          row As PivotBand, column As PivotBand, measure As Integer, value As Object)
            Dim aggregate As PivotAggregate = Nothing
            If Not results.TryGetValue((row, column, measure), aggregate) Then
                aggregate = New PivotAggregate()
                results.Add((row, column, measure), aggregate)
            End If
            aggregate.Add(value)
        End Sub

        Private Shared Function PivotValueKind(value As Object) As String
            If value Is Nothing Then Return "m"
            If TypeOf value Is String Then Return "s"
            If TypeOf value Is Boolean Then Return "b"
            If TypeOf value Is Double Then Return "n"
            If TypeOf value Is DateTime Then Return "d"
            If TypeOf value Is FormulaError Then Return "e"
            Throw New NotSupportedException("The PivotTable source contains a value of an unsupported type.")
        End Function

        Private Shared Function PivotValueText(value As Object) As String
            If value Is Nothing Then Return Nothing
            If TypeOf value Is FormulaError Then Return DirectCast(value, FormulaError).Code
            If TypeOf value Is Boolean Then Return If(CBool(value), "1", "0")
            If TypeOf value Is Double Then Return CDbl(value).ToString("R", CultureInfo.InvariantCulture)
            If TypeOf value Is DateTime Then Return Xml.XmlConvert.ToString(DirectCast(value, DateTime), Xml.XmlDateTimeSerializationMode.Unspecified)
            Return DirectCast(value, String)
        End Function

        Private NotInheritable Class PivotAxis
            Private ReadOnly _indexes As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Friend ReadOnly Items As New List(Of Object)
            Friend ReadOnly Order As Integer()
            Friend ReadOnly DisplayIndexes As Integer()

            Friend Sub New(values As Object(,), field As Integer, culture As CompareInfo, Optional additional As Object() = Nothing,
                           Optional descending As Boolean = False, Optional calculated As String() = Nothing)
                For row = 1 To values.GetUpperBound(0)
                    AddItem(values(row, field))
                Next
                For Each value In If(additional, Array.Empty(Of Object)())
                    AddItem(value)
                Next
                Order = Enumerable.Range(0, Items.Count).ToArray()
                Array.Sort(Order,
                    Function(left, right)
                        Dim comparison = CompareSortValues(Items(left), Items(right), culture, descending)
                        Return If(comparison = 0, left.CompareTo(right), comparison)
                    End Function)
                If calculated IsNot Nothing Then
                    Dim first = Items.Count
                    For Each label In calculated
                        AddItem(label)
                    Next
                    Order = Order.Concat(Enumerable.Range(first, Items.Count - first)).ToArray()
                End If
                ReDim DisplayIndexes(Items.Count - 1)
                For position = 0 To Order.Length - 1
                    DisplayIndexes(Order(position)) = position
                Next
            End Sub

            Friend Sub New(labels As Object(), descending As Boolean)
                For Each value In labels
                    AddItem(value)
                Next
                Order = Enumerable.Range(0, Items.Count).ToArray()
                If descending Then Array.Reverse(Order)
                ReDim DisplayIndexes(Items.Count - 1)
                For index = 0 To Order.Length - 1
                    DisplayIndexes(Order(index)) = index
                Next
            End Sub

            Private Sub AddItem(value As Object)
                Dim group = PivotValueKind(value) & PivotValueText(value)
                If _indexes.ContainsKey(group) Then Return
                _indexes.Add(group, Items.Count)
                Items.Add(value)
            End Sub

            Friend Function TryIndexOf(value As Object, ByRef index As Integer) As Boolean
                Return _indexes.TryGetValue(PivotValueKind(value) & PivotValueText(value), index)
            End Function

            Friend Function IndexOf(value As Object) As Integer
                Return _indexes(PivotValueKind(value) & PivotValueText(value))
            End Function
        End Class

        Private NotInheritable Class PivotReport
            Friend Name As String
            Friend Source As ExcelRange
            Friend SourceName As String
            Friend SourceLink As Uri
            Friend ExternalCache As PivotCacheDefinition
            Friend Target As ExcelCell
            Friend Bounds As ExcelRange
            Friend Fields As String()
            Friend Values As Object(,)
            Friend Layout As ExcelPivotTableLayout
            Friend RowFields As Integer()
            Friend ColumnFields As Integer()
            Friend Measures As PivotMeasure()
            Friend Filters As PivotFilter()
            Friend VisibleItems As Dictionary(Of Integer, PivotFilter)
            Friend DescendingFields As HashSet(Of Integer)
            Friend ValueFilters As PivotValueFilter()
            Friend DateGroups As PivotDateGroups
            Friend ItemGroups As PivotItemGroups
            Friend NumberGroups As Dictionary(Of Integer, PivotNumberField)
            Friend NativeDateFields As Dictionary(Of Integer, PivotAxis)
            Friend Date1904 As Boolean
            Friend DateFilters As PivotDateSelection()
            Friend CalculatedFields As Dictionary(Of Integer, PivotCalculatedField)
            Friend CalculatedItems As PivotCalculatedItem()
            Friend Calculation As FormulaCalculation
            Friend ReadOnly RawTotals As New Dictionary(Of (Row As PivotBand, Column As PivotBand, Field As Integer), PivotAggregate)
            Friend SourceFieldCount As Integer
            Friend Axes As Dictionary(Of Integer, PivotAxis)
            Friend RowBands As PivotBand()
            Friend ColumnBands As PivotBand()
            Friend ReadOnly AllRows As New PivotHierarchy()
            Friend ReadOnly AllColumns As New PivotHierarchy()
            Friend RefreshOnOpen As Boolean
            Friend ReadOnly Results As New Dictionary(Of (Row As PivotBand, Column As PivotBand, Measure As Integer), PivotAggregate)

            Friend ReadOnly Property FirstDataRow As Integer
                Get
                    If ColumnFields.Length = 0 Then Return 1
                    Return 1 + ColumnFields.Length + If(Measures.Length > 1, 1, 0)
                End Get
            End Property

            Friend ReadOnly Property FirstDataColumn As Integer
                Get
                    Return If(Layout.RowLayout = ExcelPivotRowLayout.Compact, 1, RowFields.Length)
                End Get
            End Property
        End Class

        Private NotInheritable Class PivotMeasure
            Friend Field As Integer
            Friend Caption As String
            Friend Aggregation As ExcelPivotAggregation
            Friend Display As ExcelPivotValueDisplay
            Friend BaseField As Integer
            Friend CustomNumberFormatId As UInteger?
        End Class

        Private NotInheritable Class PivotFilter
            Friend Field As Integer
            Friend Selection As HashSet(Of Integer)
        End Class

        Private NotInheritable Class PivotValueFilter
            Friend Field As Integer
            Friend Measure As Integer
            Friend Rule As ExcelPivotValueFilter
        End Class

        Private NotInheritable Class PivotBand
            Friend ReadOnly Path As Integer()
            Friend ReadOnly Children As New Dictionary(Of Integer, PivotBand)

            Friend Sub New(path As Integer())
                Me.Path = path
            End Sub
        End Class

        Private NotInheritable Class PivotHierarchy
            Friend ReadOnly Root As New PivotBand(Array.Empty(Of Integer)())

            Friend Function AddPath(path As Integer()) As PivotBand()
                Dim result(path.Length) As PivotBand
                Dim current = Root
                result(0) = current
                For depth = 0 To path.Length - 1
                    Dim child As PivotBand = Nothing
                    If Not current.Children.TryGetValue(path(depth), child) Then
                        child = New PivotBand(path.Take(depth + 1).ToArray())
                        current.Children.Add(path(depth), child)
                    End If
                    result(depth + 1) = child
                    current = child
                Next
                Return result
            End Function

            Friend Function GetReportBands(fields As Integer(), axes As Dictionary(Of Integer, PivotAxis), includeSubtotals As Boolean,
                                           includeGrand As Boolean, subtotalFirst As Boolean) As PivotBand()
                If fields.Length = 0 Then Return {Root}
                Dim bands As New List(Of PivotBand)
                AppendBands(bands, Root, fields, axes, includeSubtotals, subtotalFirst)
                If includeGrand Then bands.Add(Root)
                Return bands.ToArray()
            End Function

            Private Shared Sub AppendBands(bands As List(Of PivotBand), parent As PivotBand, fields As Integer(),
                                          axes As Dictionary(Of Integer, PivotAxis), subtotals As Boolean, subtotalFirst As Boolean)
                Dim level = parent.Path.Length
                If level = fields.Length Then
                    bands.Add(parent)
                    Return
                End If
                If level > 0 AndAlso subtotals AndAlso subtotalFirst Then bands.Add(parent)
                Dim axis = axes(fields(level))
                For Each item In parent.Children.OrderBy(Function(entry) axis.DisplayIndexes(entry.Key))
                    AppendBands(bands, item.Value, fields, axes, subtotals, subtotalFirst)
                Next
                If level > 0 AndAlso subtotals AndAlso Not subtotalFirst Then bands.Add(parent)
            End Sub
        End Class

        Private NotInheritable Class PivotAggregate
            Private _values As Integer
            Private _numbers As Integer
            Private _sum As Double
            Private _minimum As Double = Double.PositiveInfinity
            Private _maximum As Double = Double.NegativeInfinity
            Private _error As FormulaError

            Friend Sub Add(value As Object)
                If value Is Nothing Then Return
                _values += 1
                If TypeOf value Is FormulaError AndAlso _error Is Nothing Then _error = DirectCast(value, FormulaError)
                If Not TypeOf value Is Double Then Return
                Dim numeric = CDbl(value)
                _numbers += 1
                _sum += numeric
                _minimum = System.Math.Min(_minimum, numeric)
                _maximum = System.Math.Max(_maximum, numeric)
            End Sub

            Friend Function Value(aggregation As ExcelPivotAggregation) As Object
                If aggregation = ExcelPivotAggregation.Count Then Return _values
                If aggregation = ExcelPivotAggregation.CountNumbers Then Return _numbers
                If _error IsNot Nothing Then Return _error
                Select Case aggregation
                    Case ExcelPivotAggregation.Average
                        If _numbers = 0 Then Return New FormulaError("#DIV/0!")
                        Return If(Double.IsInfinity(_sum) OrElse Double.IsNaN(_sum), CObj(New FormulaError("#NUM!")), _sum / _numbers)
                    Case ExcelPivotAggregation.Minimum : Return If(_numbers = 0, 0, _minimum)
                    Case ExcelPivotAggregation.Maximum : Return If(_numbers = 0, 0, _maximum)
                    Case Else : Return If(Double.IsInfinity(_sum) OrElse Double.IsNaN(_sum), CObj(New FormulaError("#NUM!")), _sum)
                End Select
            End Function
        End Class

    End Class

End Namespace