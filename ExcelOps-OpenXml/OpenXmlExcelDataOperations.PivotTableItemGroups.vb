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
            Dim names = fields.Concat(grouped.Select(Function(item) item.Key)).ToArray()
            Dim unique As New HashSet(Of String)(fields, StringComparer.OrdinalIgnoreCase)
            Dim children As New Dictionary(Of Integer, Integer)
            For index = 0 To grouped.Length - 1
                Dim group = grouped(index)
                ValidatePivotCaption(group.Key, NameOf(group.Key))
                If Not unique.Add(group.Key) Then Throw New ArgumentException("The grouped item field name must be unique.", NameOf(layout))
                Dim source = PivotFieldIndex(names, group.First().SourceField)
                If group.Any(Function(item) Not String.Equals(names(source), item.SourceField, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("All groups in a derived field must use the same source field.", NameOf(layout))
                End If
                If dates.Sources.ContainsKey(source) OrElse dates.Fields.ContainsKey(source) OrElse children.ContainsKey(source) Then
                    Throw UnsupportedOperation("Combining manual groups with dates or using multiple parents for the same PivotTable field")
                End If
                children.Add(source, fields.Length + index)
            Next
            ' Excel refreshes group mappings in cache field order, so each child must precede its parent.
            Dim orderedNames As New List(Of String)(fields)
            Dim ready As New SortedSet(Of Integer)(children.Where(Function(item) item.Key < originalCount).Select(Function(item) item.Value))
            Dim targetIndexes(names.Length - 1) As Integer
            While ready.Count > 0
                Dim index = ready.Min
                ready.Remove(index)
                targetIndexes(index) = orderedNames.Count
                orderedNames.Add(names(index))
                Dim parent As Integer
                If children.TryGetValue(index, parent) Then ready.Add(parent)
            End While
            If orderedNames.Count <> names.Length Then Throw New ArgumentException("A PivotTable item group must ultimately use an original source field.", NameOf(layout))
            Dim culture = LoadOptions.FormulaEvaluationCulture.CompareInfo
            For root = 0 To originalCount - 1
                If Not children.ContainsKey(root) Then Continue For
                Dim chain As New List(Of Integer)
                Dim child As Integer
                Dim current = root
                While children.TryGetValue(current, child)
                    chain.Add(child)
                    current = child
                End While
                Dim definedLabels As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Dim additional As New List(Of Object)
                For Each field In chain
                    Dim groups = grouped(field - fields.Length)
                    additional.AddRange(groups.SelectMany(Function(item) item.Members).Select(AddressOf NormalizePivotGroupMember).
                        Where(Function(value) Not TypeOf value Is String OrElse Not definedLabels.Contains(CStr(value))))
                    definedLabels.UnionWith(groups.Select(Function(item) item.Caption))
                Next
                Dim originalAxis As New PivotAxis(values, root, culture, additional.ToArray())
                Dim previous = originalAxis.Items.ToArray()
                Dim source = root
                For Each index In chain
                    Dim target = targetIndexes(index)
                    Dim field = BuildPivotItemGroup(root, target, originalAxis, previous, grouped(index - fields.Length))
                    result.Fields.Add(target, field)
                    result.Sources.Add(source, field)
                    expanded(0, target) = orderedNames(target)
                    For row = 1 To values.GetUpperBound(0)
                        expanded(row, target) = field.Assignments(originalAxis.IndexOf(values(row, root)))
                    Next
                    previous = field.Assignments
                    source = target
                Next
            Next
            fields = orderedNames.ToArray()
            values = expanded
            Return result
        End Function

        Private Shared Function BuildPivotItemGroup(root As Integer, target As Integer, originalAxis As PivotAxis, previous As Object(),
                                                    groups As IEnumerable(Of ExcelPivotItemGroup)) As PivotItemGroupField
            Dim sourceItems As New PivotAxis(previous, descending:=False)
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
                    Dim index As Integer
                    If Not sourceItems.TryIndexOf(NormalizePivotGroupMember(value), index) Then
                        Throw New ArgumentException("A PivotTable group member must exist in the immediately lower field.")
                    End If
                    If Not assigned.Add(index) Then Throw New ArgumentException("A PivotTable item can belong to only one group in a field.")
                    assignments(index) = group.Caption
                Next
            Next
            For index = 0 To assignments.Length - 1
                If Not assigned.Contains(index) AndAlso TypeOf assignments(index) Is String AndAlso captions.Contains(CStr(assignments(index))) Then
                    Throw New ArgumentException("A PivotTable group caption conflicts with an ungrouped source item.")
                End If
            Next
            Return New PivotItemGroupField With {.Root = root, .Target = target, .SourceItems = originalAxis,
                .Assignments = previous.Select(Function(value) assignments(sourceItems.IndexOf(value))).ToArray()}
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
            Dim groups = cache.Select(Function(field) field.GetFirstChild(Of FieldGroup)()).ToArray()
            Dim discrete = groups.Select(Function(group) group?.GetFirstChild(Of DiscreteProperties)()).ToArray()
            Dim roots = Enumerable.Range(0, cache.Length).Where(Function(index) groups(index) IsNot Nothing AndAlso
                Not groups(index).HasChildren AndAlso PivotAttributeValue(groups(index), "par") IsNot Nothing)
            Dim visited As New HashSet(Of Integer)
            For Each root In roots
                Dim source = root
                Dim parent = PivotAttributeValue(groups(source), "par")
                Dim items = cache(root).GetFirstChild(Of SharedItems)()
                Dim previous As Object() = Nothing
                While parent IsNot Nothing
                    Dim target = PivotStoredFieldIndex(fields, parent)
                    Dim mapping = discrete(target)
                    If mapping Is Nothing Then
                        If source = root Then Exit While
                        Throw UnsupportedOperation("Refreshing mixed calendar and manual PivotTable groups")
                    End If
                    Dim labels = groups(target).GetFirstChild(Of GroupItems)()
                    If Not visited.Add(target) OrElse items Is Nothing OrElse labels Is Nothing OrElse
                        mapping.ChildElements.Count <> items.ChildElements.Count OrElse
                        groups(target).GetFirstChild(Of RangeProperties)() IsNot Nothing OrElse
                        PivotStoredFieldIndex(fields, PivotAttributeValue(groups(target), "base")) <> root Then
                        Throw UnsupportedOperation("Refreshing an inconsistent PivotTable item grouping hierarchy")
                    End If
                    If previous Is Nothing Then
                        previous = Enumerable.Range(0, items.ChildElements.Count).Select(
                            Function(index) ReadPivotCacheItem(items, index.ToString(CultureInfo.InvariantCulture))).ToArray()
                    End If
                    Dim current = mapping.ChildElements.Select(Function(item) ReadPivotCacheItem(labels, PivotAttributeValue(item, "v"))).ToArray()
                    definitions.AddRange(ReadPivotItemGroupLevel(fields(source), fields(target), previous, current))
                    previous = current
                    source = target
                    parent = PivotAttributeValue(groups(source), "par")
                End While
            Next
            If visited.Count <> discrete.Count(Function(mapping) mapping IsNot Nothing) Then
                Throw UnsupportedOperation("Refreshing a PivotTable item group without an original source field")
            End If
            Return definitions
        End Function

        Private Function ReadPivotItemGroupLevel(source As String, target As String, previous As Object(), current As Object()) As IEnumerable(Of ExcelPivotItemGroup)
            Dim seen As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Dim byCaption As New Dictionary(Of String, List(Of Object))(StringComparer.OrdinalIgnoreCase)
            Dim groupCaptions As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For position = 0 To previous.Length - 1
                Dim original = previous(position)
                Dim label = current(position)
                Dim originalKey = PivotValueKind(original) & PivotValueText(original)
                Dim labelKey = PivotValueKind(label) & PivotValueText(label)
                Dim existing As String = Nothing
                If seen.TryGetValue(originalKey, existing) Then
                    If Not String.Equals(existing, labelKey, StringComparison.OrdinalIgnoreCase) Then
                        Throw UnsupportedOperation("Refreshing a PivotTable group that splits a lower group")
                    End If
                    Continue For
                End If
                seen.Add(originalKey, labelKey)
                Dim same = String.Equals(originalKey, labelKey, StringComparison.OrdinalIgnoreCase)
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
            Return byCaption.Where(Function(item) groupCaptions.Contains(item.Key)).
                Select(Function(item) New ExcelPivotItemGroup(source, target, item.Key, item.Value))
        End Function

        Private Shared Function PivotItemGroupCacheField(report As PivotReport, field As PivotItemGroupField, axis As PivotAxis) As XElement
            If axis Is Nothing Then
                axis = New PivotAxis(report.Values, field.Target, CultureInfo.InvariantCulture.CompareInfo, field.Assignments)
            End If
            Dim targetAxis = axis
            Dim parent As PivotItemGroupField = Nothing
            report.ItemGroups.Sources.TryGetValue(field.Target, parent)
            Return PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(field.Target))),
                New XAttribute("numFmtId", 0), New XAttribute("databaseField", 0),
                PivotElement("fieldGroup", New XAttribute("base", field.Root),
                    If(parent Is Nothing, Nothing, New XAttribute("par", parent.Target)),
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
            Friend Root As Integer
            Friend Target As Integer
            Friend SourceItems As PivotAxis
            Friend Assignments As Object()
        End Class

    End Class

End Namespace
