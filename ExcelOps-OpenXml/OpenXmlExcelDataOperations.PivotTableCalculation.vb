Imports System.Globalization
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function BuildPivotReport(name As String, source As ExcelRange, sourceName As String, target As ExcelCell,
                                          layout As ExcelPivotTableLayout, mode As FormulaCalculationMode) As PivotReport
            If layout Is Nothing Then Throw New ArgumentNullException(NameOf(layout))
            If Not [Enum].IsDefined(GetType(ExcelPivotAggregation), layout.Aggregation) Then Throw New ArgumentOutOfRangeException(NameOf(layout))
            If Not [Enum].IsDefined(GetType(FormulaCalculationMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
            Dim first = source.AddressStart
            Dim last = source.AddressEnd
            If first.RowIndex >= last.RowIndex Then Throw New ArgumentException("Expected headers and at least one source row.", NameOf(source))
            Dim dataRows = CLng(last.RowIndex - first.RowIndex)
            Dim fieldCount = last.ColumnIndex - first.ColumnIndex + 1
            Dim minimumCacheLength = dataRows * (7L + 4L * fieldCount)
            Dim partLimit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
            If minimumCacheLength > partLimit OrElse (dataRows + 1) * fieldCount > Integer.MaxValue Then
                Throw New IO.InvalidDataException("The PivotTable source cannot fit within the Open XML cache part limits.")
            End If
            Dim worksheet = GetWorksheetPart(source.SheetName)
            Dim sharedStrings = WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ToArray()
            Dim values(last.RowIndex - first.RowIndex, last.ColumnIndex - first.ColumnIndex) As Object
            Dim cells = EnumerateWorksheetCells(GetSheetData(worksheet)).
                Where(Function(item) CellIsInRange(item.RowIndex, item.ColumnIndex, source)).ToArray()
            For Each item In cells
                Dim cell = item.Value
                If IsMissingFormulaResult(cell) Then
                    LookupCellValueAsObject(source.SheetName, item.RowIndex, item.ColumnIndex, mode)
                    cell = GetCell(source.SheetName, item.RowIndex, item.ColumnIndex)
                End If
                Dim value = ReadCellValue(source.SheetName, item.RowIndex, item.ColumnIndex, cell, sharedStrings)
                If TypeOf value Is DateTime Then
                    value = CDbl(DirectCast(value, DateTime).ToOADate() - If(If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False), 1462, 0))
                End If
                values(item.RowIndex - first.RowIndex, item.ColumnIndex - first.ColumnIndex) = value
            Next

            Dim fields(values.GetUpperBound(1)) As String
            Dim headers As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For column = 0 To fields.Length - 1
                Dim caption = TryCast(values(0, column), String)
                If String.IsNullOrWhiteSpace(caption) OrElse caption.Length > 255 OrElse Not headers.Add(caption) Then
                    Throw New ArgumentException("PivotTable headers must be distinct, nonempty text values of up to 255 characters.", NameOf(source))
                End If
                fields(column) = caption
            Next
            Dim rowIndex = PivotFieldIndex(fields, layout.RowField)
            Dim columnIndex = If(layout.ColumnField Is Nothing, -1, PivotFieldIndex(fields, layout.ColumnField))
            Dim valueIndex = PivotFieldIndex(fields, layout.ValueField)
            If rowIndex = columnIndex Then
                Throw New ArgumentException("The row and column fields must be distinct.", NameOf(layout))
            End If
            Dim valueCaption = If(layout.ValueCaption, PivotAggregationCaption(layout.Aggregation) & " of " & fields(valueIndex))
            ValidatePivotCaption(valueCaption, NameOf(layout.ValueCaption))
            ValidatePivotCaption(layout.RowCaption, NameOf(layout.RowCaption))
            ValidatePivotCaption(layout.ColumnCaption, NameOf(layout.ColumnCaption))
            ValidatePivotCaption(layout.TotalCaption, NameOf(layout.TotalCaption))
            If headers.Contains(valueCaption) Then Throw New ArgumentException("The value caption conflicts with a source field.", NameOf(layout))
            If layout.StyleName IsNot Nothing Then ValidatePivotCaption(layout.StyleName, NameOf(layout.StyleName))

            Dim report As New PivotReport With {.Name = name, .Source = source, .SourceName = sourceName, .Values = values,
                .Fields = fields, .Target = target, .Layout = layout, .ValueCaption = valueCaption, .RowField = rowIndex,
                .ColumnField = columnIndex, .ValueField = valueIndex}
            report.RowAxis = New PivotAxis(values, rowIndex, LoadOptions.FormulaEvaluationCulture.CompareInfo)
            report.ColumnAxis = If(columnIndex < 0, Nothing, New PivotAxis(values, columnIndex, LoadOptions.FormulaEvaluationCulture.CompareInfo))
            Dim finalRow = target.RowIndex + report.FirstDataRow + report.RowAxis.Order.Length
            Dim finalColumn = target.ColumnIndex + If(report.ColumnAxis Is Nothing, 1, report.ColumnAxis.Order.Length + 1)
            ValidateCoordinates(finalRow, finalColumn)
            report.Bounds = New ExcelRange(target, New ExcelCell(target.SheetName, finalRow, finalColumn, ExcelCell.ValueTypes.All))
            For row = 1 To values.GetUpperBound(0)
                Dim rowItem = report.RowAxis.IndexOf(values(row, rowIndex))
                Dim columnItem = If(report.ColumnAxis Is Nothing, -1, report.ColumnAxis.IndexOf(values(row, columnIndex)))
                Dim value = values(row, valueIndex)
                AddPivotResult(report, rowItem, columnItem, value)
                AddPivotResult(report, -1, columnItem, value)
                If report.ColumnAxis Is Nothing Then Continue For
                AddPivotResult(report, rowItem, -1, value)
                AddPivotResult(report, -1, -1, value)
            Next
            Return report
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

        Private Shared Sub AddPivotResult(report As PivotReport, row As Integer, column As Integer, value As Object)
            Dim aggregate As PivotAggregate = Nothing
            If Not report.Results.TryGetValue((row, column), aggregate) Then
                aggregate = New PivotAggregate()
                report.Results.Add((row, column), aggregate)
            End If
            aggregate.Add(value)
        End Sub

        Private Shared Function PivotValueKind(value As Object) As String
            If value Is Nothing Then Return "m"
            If TypeOf value Is String Then Return "s"
            If TypeOf value Is Boolean Then Return "b"
            If TypeOf value Is Double Then Return "n"
            If TypeOf value Is FormulaError Then Return "e"
            Throw New NotSupportedException("The PivotTable source contains a value of an unsupported type.")
        End Function

        Private Shared Function PivotValueText(value As Object) As String
            If value Is Nothing Then Return Nothing
            If TypeOf value Is FormulaError Then Return DirectCast(value, FormulaError).Code
            If TypeOf value Is Boolean Then Return If(CBool(value), "1", "0")
            If TypeOf value Is Double Then Return CDbl(value).ToString("R", CultureInfo.InvariantCulture)
            Return DirectCast(value, String)
        End Function

        Private NotInheritable Class PivotAxis
            Private ReadOnly _indexes As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Friend ReadOnly Items As New List(Of Object)
            Friend ReadOnly Order As Integer()
            Friend ReadOnly DisplayIndexes As Integer()

            Friend Sub New(values As Object(,), field As Integer, culture As CompareInfo)
                For row = 1 To values.GetUpperBound(0)
                    Dim value = values(row, field)
                    Dim group = PivotValueKind(value) & PivotValueText(value)
                    If _indexes.ContainsKey(group) Then Continue For
                    _indexes.Add(group, Items.Count)
                    Items.Add(value)
                Next
                Order = Enumerable.Range(0, Items.Count).ToArray()
                Array.Sort(Order,
                    Function(left, right)
                        Dim comparison = CompareSortValues(Items(left), Items(right), culture, descending:=False)
                        Return If(comparison = 0, left.CompareTo(right), comparison)
                    End Function)
                ReDim DisplayIndexes(Items.Count - 1)
                For position = 0 To Order.Length - 1
                    DisplayIndexes(Order(position)) = position
                Next
            End Sub

            Friend Function IndexOf(value As Object) As Integer
                Return _indexes(PivotValueKind(value) & PivotValueText(value))
            End Function
        End Class

        Private NotInheritable Class PivotReport
            Friend Name As String
            Friend Source As ExcelRange
            Friend SourceName As String
            Friend Target As ExcelCell
            Friend Bounds As ExcelRange
            Friend Fields As String()
            Friend Values As Object(,)
            Friend Layout As ExcelPivotTableLayout
            Friend ValueCaption As String
            Friend RowField As Integer
            Friend ColumnField As Integer
            Friend ValueField As Integer
            Friend RowAxis As PivotAxis
            Friend ColumnAxis As PivotAxis
            Friend RefreshOnOpen As Boolean
            Friend ReadOnly Results As New Dictionary(Of (Row As Integer, Column As Integer), PivotAggregate)

            Friend ReadOnly Property FirstDataRow As Integer
                Get
                    Return If(ColumnField < 0, 1, 2)
                End Get
            End Property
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