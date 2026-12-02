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
            If report.RowFields.Length <> 1 OrElse report.ColumnFields.Length > 1 OrElse
                Not report.RowFields.Concat(report.ColumnFields).Contains(field) OrElse Not report.Axes.TryGetValue(field, sourceAxis) OrElse
                report.DateGroups.Fields.ContainsKey(field) OrElse report.CalculatedFields.Count > 0 OrElse
                If(report.Layout.ValueFilters?.Count, 0) > 0 OrElse report.VisibleItems.ContainsKey(field) OrElse
                report.Measures.Any(Function(item) item.Aggregation <> ExcelPivotAggregation.Sum OrElse item.Display <> ExcelPivotValueDisplay.Normal) Then
                Throw UnsupportedOperation("Using calculated items outside a single-level, unfiltered axis with normal Sum values")
            End If
            Dim labels As New HashSet(Of String)(sourceAxis.Items.OfType(Of String)(), StringComparer.OrdinalIgnoreCase)
            Dim result As New List(Of PivotCalculatedItem)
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
                            Not sourceAxis.TryIndexOf(itemName, index) Then
                            Throw UnsupportedOperation("Referencing an existing item outside the calculated item's source field")
                        End If
                        Return Function(evaluator, cell) item.ReadValue(index)
                    End Function)
                result.Add(item)
            Next
            report.Axes(field) = New PivotAxis(report.Values, field, culture, descending:=report.DescendingFields.Contains(field),
                calculated:=definitions.Select(Function(item) item.Item).ToArray())
            Return result.ToArray()
        End Function

        Private Sub ApplyPivotCalculatedItems(report As PivotReport)
            If report.CalculatedItems.Length = 0 Then Return
            Dim field = report.CalculatedItems(0).Field
            Dim byRow = report.RowFields(0) = field
            Dim primary = If(byRow, report.AllRows, report.AllColumns)
            Dim other = If(byRow, report.AllColumns, report.AllRows)
            If primary.Root.Children.Count = 0 Then Return
            Dim leaves As IEnumerable(Of PivotBand) = If(other.Root.Children.Count = 0, {other.Root}.AsEnumerable(), other.Root.Children.Values)
            Dim evaluator As New FormulaCalculation(Me)
            For Each item In report.CalculatedItems
                Dim band = primary.AddPath({item.Index})(1)
                For Each leaf In leaves
                    For measureIndex = 0 To report.Measures.Length - 1
                        Dim index = measureIndex
                        item.ReadValue =
                            Function(member)
                                Dim existing As PivotBand = Nothing
                                Dim aggregate As PivotAggregate = Nothing
                                If primary.Root.Children.TryGetValue(member, existing) Then
                                    report.Results.TryGetValue((If(byRow, existing, leaf), If(byRow, leaf, existing), index), aggregate)
                                End If
                                Return If(aggregate?.Value(ExcelPivotAggregation.Sum), 0.0)
                            End Function
                        Dim value As Object
                        Try
                            value = evaluator.EvaluateExpression(item.Expression, report.Target)
                        Finally
                            item.ReadValue = Nothing
                        End Try
                        AddPivotResult(report.Results, If(byRow, band, leaf), If(byRow, leaf, band), index, value)
                        If leaf IsNot other.Root Then
                            AddPivotResult(report.Results, If(byRow, band, other.Root), If(byRow, other.Root, band), index, value)
                            AddPivotResult(report.Results, If(byRow, primary.Root, leaf), If(byRow, leaf, primary.Root), index, value)
                        End If
                        AddPivotResult(report.Results, report.AllRows.Root, report.AllColumns.Root, index, value)
                    Next
                Next
            Next
        End Sub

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