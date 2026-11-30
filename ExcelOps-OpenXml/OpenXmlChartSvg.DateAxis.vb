Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Function DateAxisFormat() As String
            Dim axis = _chart.CategoryAxis(_chart.PrimaryGroup)
            Dim code = CStr(Child(axis, "numFmt")?.Attribute("formatCode"))
            Return If(String.IsNullOrEmpty(code) OrElse code = "General", "yyyy-mm-dd", code)
        End Function

        Private NotInheritable Class DateCategoryScale
            Private ReadOnly _axis As XElement
            Private ReadOnly _dates As Double?()
            Private ReadOnly _minimum As Double
            Private ReadOnly _maximum As Double
            Private ReadOnly _date1904 As Boolean
            Friend ReadOnly Slot As Double

            Friend Sub New(axis As XElement, categories As String(), count As Integer, date1904 As Boolean, allowGaps As Boolean)
                _axis = axis
                _date1904 = date1904
                ReDim _dates(count - 1)
                Dim maximumSerial = If(date1904, 2957003, 2958465)
                For index = 0 To Math.Min(count, If(categories?.Length, 0)) - 1
                    Dim serial = Number(categories(index))
                    If serial.HasValue AndAlso serial.Value >= 0 AndAlso serial.Value <= maximumSerial Then _dates(index) = serial
                Next
                Dim validDates = _dates.Where(Function(serial) serial.HasValue).Select(Function(serial) serial.Value).ToArray()
                If validDates.Length = 0 OrElse (Not allowGaps AndAlso validDates.Length < count) Then
                    Throw New NotSupportedException("The date axis does not contain the required saved Excel date serials.")
                End If
                Dim sorted = validDates.Distinct().OrderBy(Function(dateValue) dateValue).ToArray()
                Dim spacing = If(sorted.Length > 1, Enumerable.Range(1, sorted.Length - 1).
                                 Min(Function(index) sorted(index) - sorted(index - 1)), 1.0)
                Dim scaling = Child(axis, "scaling")
                _minimum = If(Number(Value(scaling, "min")), If(sorted.FirstOrDefault() - spacing / 2 > 0, sorted.FirstOrDefault() - spacing / 2, 0))
                _maximum = If(Number(Value(scaling, "max")), Math.Max(_minimum + spacing, sorted.LastOrDefault() + spacing / 2))
                If _minimum < 0 OrElse _maximum <= _minimum OrElse _maximum > If(date1904, 2957004, 2958466) Then
                    Throw New NotSupportedException("The date axis has invalid scale bounds.")
                End If
                Slot = Math.Min(1, spacing / (_maximum - _minimum))
            End Sub

            Friend Function HasDate(index As Integer) As Boolean
                Return _dates(index).HasValue
            End Function

            Friend Function Serial(index As Integer) As Double
                Return _dates(index).Value
            End Function

            Friend Function Ratio(dateValue As Double) As Double
                Return Math.Max(-2, Math.Min(3, (dateValue - _minimum) / (_maximum - _minimum)))
            End Function

            Friend Iterator Function Ticks(availablePixels As Double, Optional minor As Boolean = False) As IEnumerable(Of Double)
                Dim unit = Value(_axis, If(minor, "minorTimeUnit", "majorTimeUnit"), Value(_axis, "baseTimeUnit", "days"))
                Dim approxDays = If(unit = "years", 365, If(unit = "months", 30, 1))
                Dim defaults = Math.Max(1, Math.Ceiling((_maximum - _minimum) / approxDays / Math.Max(1, availablePixels / 85)))
                If minor Then defaults = Math.Max(1, Math.Floor(defaults / 5))
                Dim interval = Number(Value(_axis, If(minor, "minorUnit", "majorUnit"))).GetValueOrDefault(defaults)
                If minor AndAlso (interval <= 0 OrElse interval > 2958466) Then Return
                If interval <= 0 OrElse interval > 2958466 Then Throw New NotSupportedException("The date axis major unit is out of range.")
                Dim first = Math.Ceiling(_minimum)
                If unit = "days" Then
                    Dim count = Math.Floor((_maximum - first) / interval)
                    If minor AndAlso Double.IsInfinity(count) Then Return
                    If minor AndAlso count > 1000 Then
                        interval *= Math.Ceiling(count / 1000)
                        count = Math.Floor((_maximum - first) / interval)
                    End If
                    If count > 1000 Then Throw New NotSupportedException("The date axis has more than 1,000 major tick intervals.")
                    For index = 0 To CInt(Math.Max(-1, count))
                        Yield first + interval * index
                    Next
                    Return
                End If
                If unit <> "months" AndAlso unit <> "years" Then
                    If minor Then Return
                    Throw New NotSupportedException($"The date axis unit '{unit}' is not supported.")
                End If
                If interval <> Math.Truncate(interval) Then
                    If minor Then Return
                    Throw New NotSupportedException("A calendar month or year interval must be an integer.")
                End If
                If first > If(_date1904, 2957003, 2958465) Then Return
                Dim origin = If(_date1904, New DateTime(1904, 1, 1), New DateTime(1899, 12, 31))
                Dim dateValue = origin.AddDays(If(Not _date1904 AndAlso first > 59, first - 1, first))
                Dim countTicks = 0
                Do
                    Dim serial = (dateValue - origin).TotalDays
                    If Not _date1904 AndAlso dateValue >= New DateTime(1900, 3, 1) Then serial += 1
                    If serial > _maximum Then Exit Do
                    If countTicks > 1000 Then
                        If minor Then Return
                        Throw New NotSupportedException("The date axis has more than 1,000 major tick intervals.")
                    End If
                    If serial >= _minimum Then Yield serial
                    countTicks += 1
                    Dim months = interval * If(unit = "years", 12, 1)
                    If months > (9999 - dateValue.Year) * 12 + (12 - dateValue.Month) Then Exit Do
                    dateValue = dateValue.AddMonths(CInt(months))
                Loop
            End Function
        End Class
    End Class

End Namespace
