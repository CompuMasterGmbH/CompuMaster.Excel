Imports System.Globalization
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotCalculatedItems(report As PivotReport, culture As CompareInfo) As PivotCalculatedItem()
            Dim definitions = If(report.Layout.CalculatedItems, Array.Empty(Of ExcelPivotCalculatedItem)())
            If definitions.Count = 0 Then Return Array.Empty(Of PivotCalculatedItem)()
            If definitions.Any(Function(item) item Is Nothing OrElse String.IsNullOrWhiteSpace(item.Formula)) Then
                Throw New ArgumentException("Expected a calculated PivotTable item and a formula.")
            End If
            Dim field = PivotFieldIndex(report.Fields, definitions(0).Field)
            Dim sourceAxis As PivotAxis = Nothing
            If Not report.RowFields.Concat(report.ColumnFields).Contains(field) OrElse Not report.Axes.TryGetValue(field, sourceAxis) OrElse
                report.DateGroups.Fields.Count > 0 OrElse report.ItemGroups.Fields.Count > 0 OrElse report.NumberGroups.Count > 0 OrElse
                If(report.Layout.ValueFilters?.Count, 0) > 0 OrElse report.VisibleItems.ContainsKey(field) OrElse
                report.Measures.Any(Function(item) item.Aggregation <> ExcelPivotAggregation.Sum OrElse item.Display <> ExcelPivotValueDisplay.Normal) Then
                Throw UnsupportedOperation("Using calculated items with grouped fields, ranked or filtered items on the calculated field, or values other than normal Sum values")
            End If
            Dim labels As New HashSet(Of String)(sourceAxis.Items.OfType(Of String)(), StringComparer.OrdinalIgnoreCase)
            Dim result As New List(Of PivotCalculatedItem)
            Dim earlier As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For Each definition In definitions
                If PivotFieldIndex(report.Fields, definition.Field) <> field Then
                    Throw UnsupportedOperation("Using calculated PivotTable items on more than one axis")
                End If
                ValidatePivotCaption(definition.Item, NameOf(definition.Item))
                If Not labels.Add(definition.Item) Then Throw New ArgumentException("The calculated item caption is already used on this axis.")
                Dim formula = OptionalStoredRuleFormula(definition.Formula)
                Dim item As New PivotCalculatedItem With {.Field = field, .Formula = formula, .Index = sourceAxis.Items.Count + result.Count}
                item.Expression = FormulaParser.ParsePivotArithmetic(formula,
                    Function(token)
                        Throw New NotSupportedException("A calculated PivotTable item requires field-qualified item names.")
                    End Function,
                    Function(fieldName, itemName)
                        Dim index As Integer
                        If Not String.Equals(report.Fields(field), fieldName, StringComparison.OrdinalIgnoreCase) OrElse
                            Not (sourceAxis.TryIndexOf(itemName, index) OrElse earlier.TryGetValue(itemName, index)) Then
                            Throw UnsupportedOperation("Using an item reference other than a source item or an earlier calculated item in the same field")
                        End If
                        Return Function(evaluator, cell) item.ReadValue(index)
                    End Function)
                result.Add(item)
                earlier.Add(definition.Item, item.Index)
            Next
            report.Axes(field) = New PivotAxis(report.Values, field, culture, descending:=report.DescendingFields.Contains(field),
                calculated:=definitions.Select(Function(item) item.Item).ToArray())
            Return result.ToArray()
        End Function

        Private Sub ApplyPivotCalculatedItems(report As PivotReport, sourceDependencies As Integer())
            If report.CalculatedItems.Length = 0 Then Return
            ' Calculated fields are evaluated after calculated items modify their source aggregates.
            Dim targets = Enumerable.Range(0, report.Measures.Length).
                Where(Function(index) Not report.CalculatedFields.ContainsKey(report.Measures(index).Field)).
                Select(Function(index) (Values:=report.Results, Index:=index)).
                Concat(sourceDependencies.Select(Function(index) (Values:=report.RawTotals, Index:=index))).ToArray()
            Dim field = report.CalculatedItems(0).Field
            Dim byRow = report.RowFields.Contains(field)
            Dim primary = If(byRow, report.AllRows, report.AllColumns)
            Dim opposite = If(byRow, report.AllColumns, report.AllRows)
            Dim primaryFields = If(byRow, report.RowFields, report.ColumnFields)
            Dim oppositeFields = If(byRow, report.ColumnFields, report.RowFields)
            Dim fieldPosition = Array.IndexOf(primaryFields, field)
            If primary.Root.Children.Count = 0 Then Return

            ' Calculated items display the combinations that have no source rows, too.
            Dim primaryMembers = PivotCalculatedAxisMembers(report, primaryFields, fieldPosition)
            Dim oppositeMembers = PivotCalculatedAxisMembers(report, oppositeFields, -1)
            ValidateCalculatedPivotGrid(report, byRow, primaryMembers, oppositeMembers, targets.Length)
            Dim oppositePaths = PivotCalculatedPaths(oppositeMembers).Select(Function(path) opposite.AddPath(path)).ToArray()
            Dim evaluator As New FormulaCalculation(Me)
            For Each item In report.CalculatedItems
                primaryMembers(fieldPosition) = {item.Index}
                For Each path In PivotCalculatedPaths(primaryMembers)
                    Dim bands = primary.AddPath(path)
                    For Each otherBands In oppositePaths
                        Dim otherLeaf = otherBands(otherBands.Length - 1)
                        For Each target In targets
                            Dim values = target.Values
                            Dim index = target.Index
                            item.ReadValue =
                                Function(member)
                                    Dim existing = FindCalculatedPivotSourceBand(primary.Root, path, fieldPosition, member)
                                    Dim aggregate As PivotAggregate = Nothing
                                    If existing IsNot Nothing Then
                                        values.TryGetValue((If(byRow, existing, otherLeaf), If(byRow, otherLeaf, existing), index), aggregate)
                                    End If
                                    Return If(aggregate?.Value(ExcelPivotAggregation.Sum), 0.0)
                                End Function
                            Dim value As Object
                            Try
                                value = evaluator.EvaluateExpression(item.Expression, report.Target)
                            Finally
                                item.ReadValue = Nothing
                            End Try
                            For Each band In bands
                                For Each otherBand In otherBands
                                    AddPivotResult(values, If(byRow, band, otherBand), If(byRow, otherBand, band), index, value)
                                Next
                            Next
                        Next
                    Next
                Next
            Next
        End Sub

        Private Shared Function PivotCalculatedAxisMembers(report As PivotReport, fields As Integer(), skipPosition As Integer) As Integer()()
            Return fields.Select(
                Function(field, index)
                    If index = skipPosition Then Return Enumerable.Range(0, report.CalculatedItems.Length).ToArray()
                    Dim filter As PivotFilter = Nothing
                    Dim order = report.Axes(field).Order
                    If Not report.VisibleItems.TryGetValue(field, filter) Then Return order
                    Return order.Where(Function(member) filter.Selection.Contains(member)).ToArray()
                End Function).ToArray()
        End Function

        Private Sub ValidateCalculatedPivotGrid(report As PivotReport, byRow As Boolean, primary As Integer()(), opposite As Integer()(),
                                                aggregateCount As Integer)
            Dim rows = CalculatedPivotAxisSize(If(byRow, primary, opposite), 1048576L - report.Target.RowIndex - report.FirstDataRow)
            Dim columns = CalculatedPivotAxisSize(If(byRow, opposite, primary),
                (16384L - report.Target.ColumnIndex - report.FirstDataColumn) \ report.Measures.Length)
            Dim limit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
            If rows * columns * Math.Max(report.Measures.Length, aggregateCount) > limit \ 14L Then
                Throw New IO.InvalidDataException("Calculated PivotTable items exceed the worksheet part size limit.")
            End If
        End Sub

        Private Shared Function CalculatedPivotAxisSize(members As Integer()(), maximum As Long) As Long
            Dim count = 1L
            If members.Any(Function(items) items.Length = 0) Then Return 0L
            For Each level In members
                If count > maximum \ level.Length Then Throw New ArgumentException("Calculated PivotTable groups do not fit on the worksheet.")
                count *= level.Length
            Next
            Return count
        End Function

        Private Shared Function PivotCalculatedPaths(members As Integer()()) As IEnumerable(Of Integer())
            Dim paths As IEnumerable(Of Integer()) = {Array.Empty(Of Integer)()}
            For Each level In members
                Dim values = level
                paths = paths.SelectMany(Function(path) values, Function(path, value) path.Append(value).ToArray())
            Next
            Return paths
        End Function

        Private Shared Function FindCalculatedPivotSourceBand(root As PivotBand, path As Integer(), fieldPosition As Integer,
                                                              value As Integer) As PivotBand
            Dim band = root
            For depth = 0 To path.Length - 1
                Dim child As PivotBand = Nothing
                If Not band.Children.TryGetValue(If(depth = fieldPosition, value, path(depth)), child) Then Return Nothing
                band = child
            Next
            Return band
        End Function

        Private Function ReadPivotCalculatedItems(cache As PivotCacheDefinition, fields As CacheField()) As ExcelPivotCalculatedItem()
            Dim collection = cache.ChildElements.FirstOrDefault(Function(child) child.LocalName = "calculatedItems")
            If collection Is Nothing Then Return Array.Empty(Of ExcelPivotCalculatedItem)()
            Dim result As New List(Of ExcelPivotCalculatedItem)
            For Each stored In collection.ChildElements
                Dim area = stored.ChildElements.FirstOrDefault(Function(child) child.LocalName = "pivotArea")
                Dim references = area?.ChildElements.FirstOrDefault(Function(child) child.LocalName = "references")
                Dim reference = references?.ChildElements.SingleOrDefault()
                Dim fieldIndex As Integer
                If reference Is Nothing OrElse reference.ChildElements.Count <> 1 OrElse
                    Not Integer.TryParse(PivotAttributeValue(reference, "field"), fieldIndex) OrElse
                    fieldIndex < 0 OrElse fieldIndex >= fields.Length Then
                    Throw UnsupportedOperation("Refreshing a calculated PivotTable item with a nonstandard source field")
                End If
                Dim name = TryCast(ReadPivotCacheItem(PivotFilterItems(fields(fieldIndex)), PivotAttributeValue(reference.FirstChild, "v")), String)
                Dim formula = PivotAttributeValue(stored, "formula")
                If String.IsNullOrEmpty(name) OrElse String.IsNullOrEmpty(formula) Then
                    Throw New IO.InvalidDataException("A calculated PivotTable item has no caption or formula.")
                End If
                result.Add(New ExcelPivotCalculatedItem(DecodeText(fields(fieldIndex).Name.Value), name, formula))
            Next
            Return result.ToArray()
        End Function

        Private Shared Function PivotCalculatedItemXml(item As PivotCalculatedItem) As XElement
            Return PivotElement("calculatedItem", New XAttribute("formula", item.Formula),
                PivotElement("pivotArea", New XAttribute("cacheIndex", 1), New XAttribute("outline", 0), New XAttribute("fieldPosition", 0),
                    PivotElement("references", New XAttribute("count", 1),
                        PivotElement("reference", New XAttribute("field", item.Field), New XAttribute("count", 1),
                            PivotElement("x", New XAttribute("v", item.Index))))))
        End Function

        Private Shared Function PivotIsCalculatedItem(report As PivotReport, field As Integer, itemIndex As Integer) As Boolean
            Return report.CalculatedItems.Any(Function(item) item.Field = field AndAlso item.Index = itemIndex)
        End Function

        Private NotInheritable Class PivotCalculatedItem
            Friend Field As Integer
            Friend Index As Integer
            Friend Formula As String
            Friend Expression As FormulaExpression
            Friend ReadValue As Func(Of Integer, Object)
        End Class

    End Class

End Namespace