Imports System.Globalization
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotDateGroups(layout As ExcelPivotTableLayout, ByRef fields As String(), ByRef values As Object(,)) As PivotDateGroups
            Dim result As New PivotDateGroups()
            Dim definitions = If(layout.DateGroups, Array.Empty(Of ExcelPivotDateGroup)())
            If definitions.Count = 0 Then Return result
            Dim original = fields
            Dim names As New HashSet(Of String)(original, StringComparer.OrdinalIgnoreCase)
            Dim width = original.Length + definitions.Count
            If CLng(values.GetLength(0)) * width > Integer.MaxValue Then Throw New IO.InvalidDataException("The grouped PivotTable source is too large.")
            Dim expanded(values.GetUpperBound(0), width - 1) As Object
            For row = 0 To values.GetUpperBound(0)
                For column = 0 To original.Length - 1
                    expanded(row, column) = values(row, column)
                Next
            Next
            Dim culture = LoadOptions.FormulaEvaluationCulture
            For index = 0 To definitions.Count - 1
                Dim definition = definitions(index)
                If definition Is Nothing OrElse Not [Enum].IsDefined(GetType(ExcelPivotDatePeriod), definition.Period) Then
                    Throw New ArgumentException("Expected a valid PivotTable date grouping.", NameOf(layout))
                End If
                ValidatePivotCaption(definition.Field, NameOf(definition.Field))
                If Not names.Add(definition.Field) Then Throw New ArgumentException("The grouped date field name must be unique.", NameOf(layout))
                Dim sourceColumn = PivotFieldIndex(original, definition.SourceField)
                If result.Fields.Values.Any(Function(item) item.Source = sourceColumn AndAlso item.Period = definition.Period) Then
                    Throw New ArgumentException("A date column can have only one grouped field for each calendar unit.", NameOf(layout))
                End If
                If result.Fields.Values.Any(Function(item) item.Source = sourceColumn AndAlso
                    (item.DayInterval > 1 OrElse definition.DayInterval > 1)) Then
                    Throw New ArgumentException("Multi-day intervals must be the only grouping for their source field.", NameOf(layout))
                End If
                Dim dates As PivotDateSource = Nothing
                If Not result.Sources.TryGetValue(sourceColumn, dates) Then
                    Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
                    Dim earliest = DateTime.MaxValue
                    Dim latest = DateTime.MinValue
                    For row = 1 To values.GetUpperBound(0)
                        If Not TypeOf values(row, sourceColumn) Is Double Then Throw UnsupportedOperation("Grouping a non-date or empty PivotTable source value")
                        Dim serial = CDbl(values(row, sourceColumn))
                        If serial < 0 OrElse (Not date1904 AndAlso serial >= 60 AndAlso serial < 61) Then
                            Throw UnsupportedOperation("Grouping a date outside the representable Excel calendar")
                        End If
                        Dim day = PivotDateTimeFromSerial(serial, date1904)
                        expanded(row, sourceColumn) = day
                        If day < earliest Then earliest = day
                        If day > latest Then latest = day
                    Next
                    Dim start = If(definition.StartDate, earliest)
                    Dim finish = If(definition.EndDate, latest)
                    If start > finish Then Throw New ArgumentException("The fixed PivotTable grouping boundary leaves no valid date interval.", NameOf(layout))
                    dates = New PivotDateSource With {.Start = start, .End = finish, .Minimum = earliest,
                        .Maximum = latest,
                        .FixedStart = definition.StartDate, .FixedEnd = definition.EndDate,
                        .Axis = New PivotAxis(expanded, sourceColumn, culture.CompareInfo)}
                    result.Sources.Add(sourceColumn, dates)
                ElseIf Not Nullable.Equals(dates.FixedStart, definition.StartDate) OrElse Not Nullable.Equals(dates.FixedEnd, definition.EndDate) Then
                    Throw New ArgumentException("Calendar groups of the same field must use the same date boundaries.", NameOf(layout))
                End If
                Dim target = original.Length + index
                Dim group As New PivotDateField With {.Source = sourceColumn, .Period = definition.Period, .DayInterval = definition.DayInterval}
                If dates.Parent < 0 OrElse CInt(group.Period) < CInt(result.Fields(dates.Parent).Period) Then dates.Parent = target
                group.Labels = {"<" & dates.Start.ToString("d", culture)}.Concat(PivotDateBucketLabels(group, dates, culture)).
                    Append(">" & dates.End.ToString("d", culture)).Cast(Of Object)().ToArray()
                expanded(0, target) = definition.Field
                For row = 1 To values.GetUpperBound(0)
                    Dim day = DirectCast(expanded(row, sourceColumn), DateTime)
                    Dim offset As Integer
                    If day < dates.Start Then
                        offset = 0
                    ElseIf day > dates.End Then
                        offset = group.Labels.Length - 1
                    Else
                        offset = PivotDateBucketOffset(group, dates.Start, day)
                    End If
                    expanded(row, target) = group.Labels(offset)
                Next
                result.Fields.Add(target, group)
            Next
            fields = original.Concat(definitions.Select(Function(item) item.Field)).ToArray()
            values = expanded
            Return result
        End Function

        Private Function PivotDateBucketLabels(group As PivotDateField, dates As PivotDateSource, culture As CultureInfo) As IEnumerable(Of String)
            Select Case group.Period
                Case ExcelPivotDatePeriod.Year
                    Return Enumerable.Range(dates.Start.Year, dates.End.Year - dates.Start.Year + 1).
                        Select(Function(year) year.ToString(CultureInfo.InvariantCulture))
                Case ExcelPivotDatePeriod.Quarter
                    Return Enumerable.Range(1, 4).Select(Function(quarter) "Q" & quarter.ToString(CultureInfo.InvariantCulture))
                Case ExcelPivotDatePeriod.Month
                    Return Enumerable.Range(1, 12).Select(Function(month) PivotCalendarMonthLabel(month, culture))
                Case ExcelPivotDatePeriod.Day
                    If group.DayInterval = 1 Then
                        Dim leapYear As New DateTime(2000, 1, 1)
                        Return Enumerable.Range(0, 366).Select(Function(index) PivotCalendarDayLabel(leapYear.AddDays(index), culture))
                    End If
                    Dim span = (dates.End.Date - dates.Start.Date).Days
                    Dim count = span \ group.DayInterval + 1
                    Dim partLimit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
                    If count > System.Math.Min(1048574, partLimit \ 24) Then Throw New IO.InvalidDataException("The PivotTable day intervals cannot fit within the Open XML cache part limits.")
                    Return Enumerable.Range(0, count).Select(
                        Function(index)
                            Dim first = index * group.DayInterval
                            Dim last = first + System.Math.Min(span - first, group.DayInterval - 1)
                            Return dates.Start.Date.AddDays(first).ToString("d", culture) & " - " & dates.Start.Date.AddDays(last).ToString("d", culture)
                        End Function)
                Case ExcelPivotDatePeriod.Hour
                    Return Enumerable.Range(0, 24).Select(Function(hour) hour.ToString("00", CultureInfo.InvariantCulture))
                Case Else
                    Return Enumerable.Range(0, 60).Select(Function(unit) ":" & unit.ToString("00", CultureInfo.InvariantCulture))
            End Select
        End Function

        Private Shared Function PivotCalendarMonthLabel(month As Integer, culture As CultureInfo) As String
            Dim caption = culture.DateTimeFormat.GetAbbreviatedMonthName(month)
            If culture.TwoLetterISOLanguageName <> "de" Then Return caption
            Return If(month = 3, "Mrz", caption.TrimEnd("."c))
        End Function

        Private Shared Function PivotCalendarDayLabel(day As DateTime, culture As CultureInfo) As String
            Dim month = PivotCalendarMonthLabel(day.Month, culture)
            If culture.TwoLetterISOLanguageName = "de" Then Return day.Day.ToString("00", culture) & ". " & month
            Return day.Day.ToString(CultureInfo.InvariantCulture) & "-" & month
        End Function

        Private Shared Function PivotDateBucketOffset(group As PivotDateField, start As DateTime, day As DateTime) As Integer
            Select Case group.Period
                Case ExcelPivotDatePeriod.Year : Return day.Year - start.Year + 1
                Case ExcelPivotDatePeriod.Quarter : Return (day.Month - 1) \ 3 + 1
                Case ExcelPivotDatePeriod.Month : Return day.Month
                Case ExcelPivotDatePeriod.Day
                    If group.DayInterval > 1 Then Return (day.Date - start.Date).Days \ group.DayInterval + 1
                    Return New DateTime(2000, day.Month, day.Day).DayOfYear
                Case ExcelPivotDatePeriod.Hour : Return day.Hour + 1
                Case ExcelPivotDatePeriod.Minute : Return day.Minute + 1
                Case Else : Return day.Second + 1
            End Select
        End Function

        Private Shared Function PivotDateFromSerial(serial As Double, date1904 As Boolean) As DateTime
            Return PivotDateTimeFromSerial(serial, date1904).Date
        End Function

        Private Shared Function PivotDateTimeFromSerial(serial As Double, date1904 As Boolean) As DateTime
            Return DateTime.FromOADate(serial + If(date1904, 1462, If(serial < 60, 1, 0)))
        End Function

        Private Shared Function PivotDateSerial(day As DateTime, date1904 As Boolean) As Double
            Dim serial = day.Date.ToOADate()
            If date1904 Then Return serial - 1462
            Return If(day.Date < New DateTime(1900, 3, 1), serial - 1, serial)
        End Function

        Private Shared Function PivotDateInRange(value As Object, filter As PivotDateSelection) As Boolean
            Dim day As Double
            If TypeOf value Is DateTime Then
                day = PivotDateSerial(DirectCast(value, DateTime), filter.Date1904)
            ElseIf TypeOf value Is Double Then
                day = System.Math.Floor(CDbl(value))
            Else
                Return False
            End If
            Return day >= filter.Start AndAlso day <= filter.Finish
        End Function

        Private NotInheritable Class PivotDateSelection
            Friend Field As Integer
            Friend Start As Double
            Friend Finish As Double
            Friend Date1904 As Boolean
        End Class

        Private Shared Function PivotDatePeriodToken(period As ExcelPivotDatePeriod) As String
            Select Case period
                Case ExcelPivotDatePeriod.Year : Return "years"
                Case ExcelPivotDatePeriod.Quarter : Return "quarters"
                Case ExcelPivotDatePeriod.Month : Return "months"
                Case ExcelPivotDatePeriod.Day : Return "days"
                Case ExcelPivotDatePeriod.Hour : Return "hours"
                Case ExcelPivotDatePeriod.Minute : Return "minutes"
                Case Else : Return "seconds"
            End Select
        End Function

        Private NotInheritable Class PivotDateGroups
            Friend ReadOnly Fields As New Dictionary(Of Integer, PivotDateField)
            Friend ReadOnly Sources As New Dictionary(Of Integer, PivotDateSource)
        End Class

        Private NotInheritable Class PivotDateField
            Friend Source As Integer
            Friend Period As ExcelPivotDatePeriod
            Friend DayInterval As Integer
            Friend Labels As Object()
        End Class

        Private NotInheritable Class PivotDateSource
            Friend Parent As Integer = -1
            Friend Start As DateTime
            Friend [End] As DateTime
            Friend Minimum As DateTime
            Friend Maximum As DateTime
            Friend FixedStart As DateTime?
            Friend FixedEnd As DateTime?
            Friend Axis As PivotAxis
        End Class

    End Class

End Namespace