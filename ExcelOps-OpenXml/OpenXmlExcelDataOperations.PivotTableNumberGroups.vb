Imports System.Globalization
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotNumberGroups(layout As ExcelPivotTableLayout, originalCount As Integer, dates As PivotDateGroups,
                                                  manual As PivotItemGroups, fields As String(), values As Object(,)) As Dictionary(Of Integer, PivotNumberField)
            Dim result As New Dictionary(Of Integer, PivotNumberField)
            Dim definitions = If(layout.NumberGroups, Array.Empty(Of ExcelPivotNumberGroup)())
            If definitions.Count = 0 Then Return result
            Dim originals = fields.Take(originalCount).ToArray()
            Dim culture = LoadOptions.FormulaEvaluationCulture
            For Each definition In definitions
                If definition Is Nothing Then Throw New ArgumentException("Expected a numeric PivotTable grouping.", NameOf(layout))
                Dim field = PivotFieldIndex(originals, definition.Field)
                If result.ContainsKey(field) OrElse dates.Sources.ContainsKey(field) OrElse manual.HasField(field) Then
                    Throw UnsupportedOperation("Using multiple groupings on the same numeric PivotTable source field")
                End If
                result.Add(field, BuildPivotNumberGroup(values, field, definition, culture))
            Next
            Return result
        End Function

        Private Function BuildPivotNumberGroup(values As Object(,), field As Integer, definition As ExcelPivotNumberGroup,
                                               culture As CultureInfo) As PivotNumberField
            Dim raw(values.GetUpperBound(0)) As Double
            Dim minimum = Double.PositiveInfinity
            Dim maximum = Double.NegativeInfinity
            Dim integral = True
            For row = 1 To values.GetUpperBound(0)
                If Not TypeOf values(row, field) Is Double Then Throw UnsupportedOperation("Grouping a non-numeric or empty PivotTable source value")
                Dim value = CDbl(values(row, field))
                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw UnsupportedOperation("Grouping a non-finite PivotTable source value")
                raw(row) = value
                minimum = System.Math.Min(minimum, value)
                maximum = System.Math.Max(maximum, value)
                integral = integral AndAlso IsWholePivotNumber(value)
            Next
            Dim start = If(definition.StartValue, minimum)
            Dim finish = If(definition.EndValue, maximum)
            If start > finish Then Throw New ArgumentException("The fixed PivotTable grouping boundary leaves no valid numeric interval.")
            Dim interval = definition.Interval
            Dim span = System.Math.Round((finish - start) / interval, 12)
            Dim count = System.Math.Max(1, System.Math.Ceiling(span))
            Dim partLimit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
            If Double.IsNaN(count) OrElse count > System.Math.Min(1048574, partLimit \ 12) Then
                Throw New IO.InvalidDataException("The numeric PivotTable groups cannot fit within the Open XML cache part limits.")
            End If
            Dim bucketCount = CInt(count)
            Dim groupEnd = If(span = count OrElse start = finish, finish, start + count * interval)
            If Double.IsInfinity(groupEnd) Then Throw New ArgumentException("The numeric PivotTable group boundaries are out of range.")
            Dim integerLabels = integral AndAlso IsWholePivotNumber(start) AndAlso IsWholePivotNumber(finish) AndAlso IsWholePivotNumber(interval)
            Dim labels(bucketCount + 1) As Object
            labels(0) = "<" & start.ToString("G15", culture)
            For bucket = 0 To bucketCount - 1
                Dim low = start + bucket * interval
                Dim high = start + (bucket + 1.0) * interval
                If bucket = bucketCount - 1 AndAlso span = bucketCount Then
                    high = finish
                ElseIf integerLabels Then
                    high -= 1
                End If
                labels(bucket + 1) = low.ToString("G15", culture) & "-" & high.ToString("G15", culture)
            Next
            labels(bucketCount + 1) = ">" & groupEnd.ToString("G15", culture)
            If labels.Distinct().Count() <> labels.Length Then
                Throw UnsupportedOperation("Grouping PivotTable values whose displayed interval labels are indistinguishable")
            End If
            Dim sourceItems As New PivotAxis(values, field, culture.CompareInfo)
            For row = 1 To raw.Length - 1
                Dim value = raw(row)
                If value < start Then
                    values(row, field) = labels(0)
                ElseIf value > finish Then
                    values(row, field) = labels(bucketCount + 1)
                Else
                    Dim bucket = System.Math.Floor(System.Math.Round((value - start) / interval, 12))
                    values(row, field) = labels(CInt(System.Math.Min(bucket, bucketCount - 1)) + 1)
                End If
            Next
            Return New PivotNumberField With {.Raw = raw, .SourceItems = sourceItems, .Labels = labels, .Definition = definition,
                .Start = start, .Finish = finish, .Minimum = minimum, .Maximum = maximum, .Integral = integral}
        End Function

        Private Shared Function IsWholePivotNumber(value As Double) As Boolean
            Return value = System.Math.Truncate(value)
        End Function

        Private Shared Function PivotRawSourceValue(report As PivotReport, row As Integer, field As Integer) As Object
            Dim group As PivotNumberField = Nothing
            If report.NumberGroups.TryGetValue(field, group) Then Return group.Raw(row)
            Return report.Values(row, field)
        End Function

        Private Function ReadPivotNumberGroups(cache As CacheField(), fields As String()) As IReadOnlyList(Of ExcelPivotNumberGroup)
            Dim result As New List(Of ExcelPivotNumberGroup)
            For index = 0 To cache.Length - 1
                Dim fieldGroup = cache(index).GetFirstChild(Of FieldGroup)()
                Dim range = fieldGroup?.GetFirstChild(Of RangeProperties)()
                If range Is Nothing Then Continue For
                Dim grouping = PivotAttributeValue(range, "groupBy")
                If grouping IsNot Nothing AndAlso grouping <> "range" Then Continue For
                If PivotStoredFieldIndex(fields, PivotAttributeValue(fieldGroup, "base")) <> index OrElse
                    PivotAttributeValue(fieldGroup, "par") IsNot Nothing Then Throw UnsupportedOperation("Refreshing a nested numeric PivotTable group")
                Dim interval = Xml.XmlConvert.ToDouble(If(PivotAttributeValue(range, "groupInterval"), "1"))
                Dim start = ReadFixedPivotNumberBound(range, "autoStart", "startNum")
                Dim finish = ReadFixedPivotNumberBound(range, "autoEnd", "endNum")
                result.Add(New ExcelPivotNumberGroup(fields(index), interval, start, finish))
            Next
            Return result
        End Function

        Private Shared Function ReadFixedPivotNumberBound(range As RangeProperties, autoAttribute As String, valueAttribute As String) As Double?
            If Not {"0", "false"}.Contains(PivotAttributeValue(range, autoAttribute)) Then Return Nothing
            Return Xml.XmlConvert.ToDouble(PivotAttributeValue(range, valueAttribute))
        End Function

        Private Shared Function PivotNumberGroupCacheField(name As String, index As Integer, group As PivotNumberField) As XElement
            Return PivotElement("cacheField", New XAttribute("name", EncodeText(name)), New XAttribute("numFmtId", 0),
                PivotElement("sharedItems", New XAttribute("containsSemiMixedTypes", 0), New XAttribute("containsString", 0),
                    New XAttribute("containsNumber", 1), If(group.Integral, New XAttribute("containsInteger", 1), Nothing),
                    New XAttribute("minValue", group.Minimum), New XAttribute("maxValue", group.Maximum),
                    New XAttribute("count", group.SourceItems.Items.Count), group.SourceItems.Items.Select(AddressOf PivotValueXml)),
                PivotElement("fieldGroup", New XAttribute("base", index),
                    PivotElement("rangePr", New XAttribute("startNum", group.Start), New XAttribute("endNum", group.Finish),
                        If(group.Definition.StartValue.HasValue, New XAttribute("autoStart", 0), Nothing),
                        If(group.Definition.EndValue.HasValue, New XAttribute("autoEnd", 0), Nothing),
                        If(group.Definition.Interval <> 1, New XAttribute("groupInterval", group.Definition.Interval), Nothing)),
                    PivotElement("groupItems", New XAttribute("count", group.Labels.Length), group.Labels.Select(AddressOf PivotValueXml))))
        End Function

        Private NotInheritable Class PivotNumberField
            Friend Raw As Double()
            Friend SourceItems As PivotAxis
            Friend Labels As Object()
            Friend Definition As ExcelPivotNumberGroup
            Friend Start As Double
            Friend Finish As Double
            Friend Minimum As Double
            Friend Maximum As Double
            Friend Integral As Boolean
        End Class

    End Class

End Namespace
