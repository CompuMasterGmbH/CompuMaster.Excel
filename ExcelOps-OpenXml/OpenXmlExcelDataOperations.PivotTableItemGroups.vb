Imports System.Globalization
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotItemGroups(layout As ExcelPivotTableLayout, originalCount As Integer, dates As PivotDateGroups,
                                                ByRef fields As String(), ByRef values As Object(,)) As PivotItemGroups
            Dim result As New PivotItemGroups()
            Dim definitions = If(layout.ItemGroups, Array.Empty(Of ExcelPivotItemGroup)())
            If definitions.Count = 0 Then Return result
            If definitions.Any(Function(item) item Is Nothing) Then Throw New ArgumentException("Expected a PivotTable item group.", NameOf(layout))
            Dim grouped = definitions.GroupBy(Function(item) item.Field, StringComparer.OrdinalIgnoreCase).ToArray()
            Dim width = fields.Length + grouped.Length
            If CLng(values.GetLength(0)) * width > Integer.MaxValue Then Throw New IO.InvalidDataException("The grouped PivotTable source is too large.")
            Dim expanded(values.GetUpperBound(0), width - 1) As Object
            For row = 0 To values.GetUpperBound(0)
                For column = 0 To values.GetUpperBound(1)
                    expanded(row, column) = values(row, column)
                Next
            Next
            Dim names As New HashSet(Of String)(fields, StringComparer.OrdinalIgnoreCase)
            Dim originals = fields.Take(originalCount).ToArray()
            Dim culture = LoadOptions.FormulaEvaluationCulture.CompareInfo
            Dim target = fields.Length
            For Each group In grouped
                ValidatePivotCaption(group.Key, NameOf(group.Key))
                If Not names.Add(group.Key) Then Throw New ArgumentException("The grouped item field name must be unique.", NameOf(layout))
                Dim source = PivotFieldIndex(originals, group.First().SourceField)
                If result.Sources.ContainsKey(source) OrElse dates.Sources.ContainsKey(source) OrElse
                    group.Any(Function(item) Not String.Equals(originals(source), item.SourceField, StringComparison.OrdinalIgnoreCase)) Then
                    Throw UnsupportedOperation("Using more than one grouping level or combining item and date groups on the same PivotTable source field")
                End If
                Dim field = BuildPivotItemGroup(values, source, target, group, culture)
                result.Fields.Add(target, field)
                result.Sources.Add(source, field)
                expanded(0, target) = group.Key
                For row = 1 To values.GetUpperBound(0)
                    expanded(row, target) = field.Assignments(field.SourceItems.IndexOf(values(row, source)))
                Next
                target += 1
            Next
            fields = fields.Concat(grouped.Select(Function(item) item.Key)).ToArray()
            values = expanded
            Return result
        End Function

        Private Shared Function BuildPivotItemGroup(values As Object(,), source As Integer, target As Integer,
                                                    groups As IEnumerable(Of ExcelPivotItemGroup), culture As CompareInfo) As PivotItemGroupField
            Dim members = groups.SelectMany(Function(group) group.Members).Select(AddressOf NormalizePivotGroupMember).ToArray()
            Dim sourceItems As New PivotAxis(values, source, culture, members)
            Dim captions As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            Dim assignments = sourceItems.Items.ToArray()
            Dim assigned As New HashSet(Of Integer)
            For Each group In groups
                ValidatePivotCaption(group.Caption, NameOf(group.Caption))
                If Not captions.Add(group.Caption) Then Throw New ArgumentException("A grouped field cannot contain duplicate group captions.")
                If group.Members.Count = 1 AndAlso String.Equals(TryCast(group.Members(0), String), group.Caption, StringComparison.OrdinalIgnoreCase) Then
                    Throw New ArgumentException("A single-member group must use a distinct group caption.")
                End If
                For Each value In group.Members
                    Dim index = sourceItems.IndexOf(NormalizePivotGroupMember(value))
                    If Not assigned.Add(index) Then Throw New ArgumentException("A PivotTable item can belong to only one group in a field.")
                    assignments(index) = group.Caption
                Next
            Next
            For index = 0 To assignments.Length - 1
                If Not assigned.Contains(index) AndAlso TypeOf assignments(index) Is String AndAlso captions.Contains(CStr(assignments(index))) Then
                    Throw New ArgumentException("A PivotTable group caption conflicts with an ungrouped source item.")
                End If
            Next
            Return New PivotItemGroupField With {.Source = source, .Target = target, .SourceItems = sourceItems, .Assignments = assignments}
        End Function

        Private Shared Function NormalizePivotGroupMember(value As Object) As Object
            Dim normalized = NormalizePivotFilterValue(value, False)
            If normalized Is Nothing OrElse TypeOf normalized Is String OrElse TypeOf normalized Is Boolean OrElse
                TypeOf normalized Is FormulaError Then Return normalized
            If TypeOf normalized Is Double AndAlso Not Double.IsNaN(CDbl(normalized)) AndAlso Not Double.IsInfinity(CDbl(normalized)) Then Return normalized
            Throw New ArgumentException("A PivotTable group member must be a supported scalar source value.")
        End Function

        Private Function ReadPivotItemGroups(cache As CacheField(), fields As String()) As IReadOnlyList(Of ExcelPivotItemGroup)
            Dim definitions As New List(Of ExcelPivotItemGroup)
            For index = 0 To cache.Length - 1
                Dim group = cache(index).GetFirstChild(Of FieldGroup)()
                Dim mapping = group?.GetFirstChild(Of DiscreteProperties)()
                If mapping Is Nothing Then Continue For
                Dim source = PivotStoredFieldIndex(fields, PivotAttributeValue(group, "base"))
                Dim items = cache(source).GetFirstChild(Of SharedItems)()
                Dim labels = group.GetFirstChild(Of GroupItems)()
                Dim parent = cache(source).GetFirstChild(Of FieldGroup)()
                If items Is Nothing OrElse labels Is Nothing OrElse mapping.ChildElements.Count <> items.ChildElements.Count OrElse
                    group.GetFirstChild(Of RangeProperties)() IsNot Nothing OrElse PivotAttributeValue(group, "par") IsNot Nothing OrElse
                    parent Is Nothing OrElse parent.HasChildren OrElse
                    PivotStoredFieldIndex(fields, PivotAttributeValue(parent, "par")) <> index Then
                    Throw UnsupportedOperation("Refreshing a PivotTable with a multilevel or unsupported item group")
                End If
                Dim byCaption As New Dictionary(Of String, List(Of Object))(StringComparer.OrdinalIgnoreCase)
                Dim groupCaptions As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                For position = 0 To mapping.ChildElements.Count - 1
                    Dim original = ReadPivotCacheItem(items, position.ToString(CultureInfo.InvariantCulture))
                    Dim label = ReadPivotCacheItem(labels, PivotAttributeValue(mapping.ChildElements(position), "v"))
                    Dim same = String.Equals(PivotValueKind(original) & PivotValueText(original),
                        PivotValueKind(label) & PivotValueText(label), StringComparison.OrdinalIgnoreCase)
                    Dim caption = TryCast(label, String)
                    If caption Is Nothing Then
                        If Not same Then Throw UnsupportedOperation("Refreshing a PivotTable with a non-text item group caption")
                        Continue For
                    End If
                    Dim members As List(Of Object) = Nothing
                    If Not byCaption.TryGetValue(caption, members) Then
                        members = New List(Of Object)
                        byCaption.Add(caption, members)
                    End If
                    members.Add(original)
                    If Not same Then groupCaptions.Add(caption)
                Next
                If groupCaptions.Count = 0 Then Throw UnsupportedOperation("Refreshing a PivotTable with an empty item group")
                definitions.AddRange(byCaption.Where(Function(item) groupCaptions.Contains(item.Key)).
                    Select(Function(item) New ExcelPivotItemGroup(fields(source), fields(index), item.Key, item.Value)))
            Next
            Return definitions
        End Function

        Private Shared Function PivotItemGroupCacheField(report As PivotReport, field As PivotItemGroupField, axis As PivotAxis) As XElement
            If axis Is Nothing Then
                axis = New PivotAxis(report.Values, field.Target, CultureInfo.InvariantCulture.CompareInfo, field.Assignments)
            End If
            Dim targetAxis = axis
            Return PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(field.Target))),
                New XAttribute("numFmtId", 0), New XAttribute("databaseField", 0),
                PivotElement("fieldGroup", New XAttribute("base", field.Source),
                    PivotElement("discretePr", New XAttribute("count", field.Assignments.Length),
                        field.Assignments.Select(Function(label) PivotElement("x", New XAttribute("v", targetAxis.IndexOf(label))))),
                    PivotElement("groupItems", New XAttribute("count", axis.Items.Count), axis.Items.Select(AddressOf PivotValueXml))))
        End Function

        Private NotInheritable Class PivotItemGroups
            Friend ReadOnly Fields As New Dictionary(Of Integer, PivotItemGroupField)
            Friend ReadOnly Sources As New Dictionary(Of Integer, PivotItemGroupField)

            Friend Function HasField(field As Integer) As Boolean
                Return Fields.ContainsKey(field) OrElse Sources.ContainsKey(field)
            End Function

            Friend Function AdditionalItems(field As Integer) As Object()
                Dim entry As PivotItemGroupField = Nothing
                If Fields.TryGetValue(field, entry) Then Return entry.Assignments
                If Sources.TryGetValue(field, entry) Then Return entry.SourceItems.Items.ToArray()
                Return Nothing
            End Function
        End Class

        Private NotInheritable Class PivotItemGroupField
            Friend Source As Integer
            Friend Target As Integer
            Friend SourceItems As PivotAxis
            Friend Assignments As Object()
        End Class

    End Class

End Namespace
