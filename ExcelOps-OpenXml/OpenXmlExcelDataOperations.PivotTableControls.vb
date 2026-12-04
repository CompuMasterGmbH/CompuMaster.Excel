Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly PivotSlicerNamespace As XNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        Private Shared ReadOnly PivotTimelineNamespace As XNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"

        ''' <summary>Lists the stored slicer and timeline caches connected to PivotTables.</summary>
        ''' <returns>Detached workbook control metadata.</returns>
        Public Function GetPivotControls() As IReadOnlyList(Of ExcelPivotControlInfo)
            Using LockWorkbookOperation()
                Return Array.AsReadOnly(ReadPivotControls().Select(
                    Function(control) New ExcelPivotControlInfo(control.Name, control.SourceField, control.IsTimeline,
                        control.Targets.Select(Function(target) target.Name).ToArray())).ToArray())
            End Using
        End Function

        ''' <summary>Changes the selection of an existing local worksheet PivotTable slicer.</summary>
        ''' <param name="name">Name returned by <see cref="GetPivotControls"/>.</param>
        ''' <param name="values">Selected values. An empty sequence clears the selection filter.</param>
        ''' <param name="calculationMode">Specifies how missing source formula values are handled.</param>
        ''' <remarks>Updates every applicable report and the control cache together. The field must already be on an axis or in the report filters.</remarks>
        Public Sub SetPivotSlicerSelection(name As String, values As IEnumerable(Of Object), calculationMode As FormulaCalculationMode)
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            Using LockWorkbookOperation()
                Dim control = RequirePivotControl(name, timeline:=False)
                Dim existing = FindPivotControlTarget(control)
                RefreshSharedWorksheetPivot(existing, calculationMode, control, values.ToArray(), Nothing)
            End Using
        End Sub

        ''' <summary>Changes the inclusive date selection of an existing local PivotTable timeline.</summary>
        ''' <param name="name">Name returned by <see cref="GetPivotControls"/>.</param>
        ''' <param name="startDate">First included calendar date.</param>
        ''' <param name="endDate">Last included calendar date.</param>
        ''' <param name="calculationMode">Specifies how missing source formula values are handled.</param>
        Public Sub SetPivotTimelineSelection(name As String, startDate As DateTime, endDate As DateTime, calculationMode As FormulaCalculationMode)
            Using LockWorkbookOperation()
                Dim control = RequirePivotControl(name, timeline:=True)
                Dim selection As New ExcelPivotDateFilter(control.SourceField, startDate, endDate)
                Dim existing = FindPivotControlTarget(control)
                RefreshSharedWorksheetPivot(existing, calculationMode, control, Nothing, selection)
            End Using
        End Sub

        ''' <summary>Clears the date selection of a local worksheet PivotTable timeline.</summary>
        ''' <param name="name">Name returned by <see cref="GetPivotControls"/>.</param>
        ''' <param name="calculationMode">Specifies how missing source formula values are handled.</param>
        Public Sub ClearPivotTimelineSelection(name As String, calculationMode As FormulaCalculationMode)
            Using LockWorkbookOperation()
                Dim control = RequirePivotControl(name, timeline:=True)
                RefreshSharedWorksheetPivot(FindPivotControlTarget(control), calculationMode, control)
            End Using
        End Sub

        Private Function ReadPivotControls() As PivotControl()
            Dim result As New List(Of PivotControl)
            For Each relation In WorkbookPart.Parts
                Dim part = relation.OpenXmlPart
                Dim timeline = part.RelationshipType.EndsWith("/timelineCache", StringComparison.Ordinal)
                If Not timeline AndAlso Not part.RelationshipType.EndsWith("/slicerCache", StringComparison.Ordinal) Then Continue For
                Dim root As XElement
                Using input = part.GetStream(FileMode.Open, FileAccess.Read), reader = XmlReader.Create(input, PackageXmlReaderSettings())
                    root = XElement.Load(reader)
                End Using
                Dim ns = If(timeline, PivotTimelineNamespace, PivotSlicerNamespace)
                Dim data = If(timeline, root.Element(ns + "state"), root.Element(ns + "data")?.Element(ns + "tabular"))
                Dim targets = If(root.Element(ns + "pivotTables")?.Elements(ns + "pivotTable"), Enumerable.Empty(Of XElement)()).
                    Select(Function(item) (Sheet:=CType(item.Attribute("tabId"), UInteger?), Name:=CStr(item.Attribute("name")))).
                    Where(Function(target) target.Sheet.HasValue AndAlso Not String.IsNullOrEmpty(target.Name)).ToArray()
                Dim name = CStr(root.Attribute("name"))
                If String.IsNullOrEmpty(name) Then Continue For
                result.Add(New PivotControl With {.Name = name, .SourceField = CStr(root.Attribute("sourceName")), .IsTimeline = timeline,
                    .Relationship = relation.RelationshipId, .CacheId = CStr(data?.Attribute("pivotCacheId")), .Root = root, .Data = data, .Targets = targets})
            Next
            Return result.ToArray()
        End Function

        Private Function RequirePivotControl(name As String, timeline As Boolean) As PivotControl
            Dim control = ReadPivotControls().SingleOrDefault(Function(item) item.IsTimeline = timeline AndAlso
                String.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase))
            If control Is Nothing Then Throw New ArgumentException("The workbook has no PivotTable control cache with that name.", NameOf(name))
            If control.CacheId Is Nothing OrElse String.IsNullOrEmpty(control.SourceField) Then
                Throw UnsupportedOperation("Changing a PivotTable control with a non-tabular data source")
            End If
            Return control
        End Function

        Private Function FindPivotControlTarget(control As PivotControl) As PivotTablePart
            If control.Targets.Length = 0 Then Throw UnsupportedOperation("Changing a PivotTable control without an attached report")
            Dim reference = control.Targets(0)
            Dim sheet = WorkbookSheets().SingleOrDefault(Function(item) item.SheetId.Value = reference.Sheet.Value)
            If sheet Is Nothing Then Throw New IO.InvalidDataException("A PivotTable control refers to a missing worksheet.")
            Dim pivot = RequireWorksheetPivot(DirectCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart), reference.Name)
            If Not String.Equals(PivotCompatibilityCacheId(pivot.PivotTableCacheDefinitionPart?.PivotCacheDefinition), control.CacheId,
                StringComparison.Ordinal) Then Throw UnsupportedOperation("Changing a PivotTable control whose cache binding is inconsistent")
            Return pivot
        End Function

        Private Shared Function PivotCompatibilityCacheId(cache As PivotCacheDefinition) As String
            Dim extension = cache?.Descendants().FirstOrDefault(Function(item) item.LocalName = "pivotCacheDefinition" AndAlso
                item.NamespaceUri = PivotSlicerNamespace.NamespaceName)
            Return PivotAttributeValue(extension, "pivotCacheId")
        End Function

        Private Function LinkedPivotControls(cache As PivotTableCacheDefinitionPart) As PivotControl()
            Dim id = PivotCompatibilityCacheId(cache?.PivotCacheDefinition)
            If id Is Nothing Then Return Array.Empty(Of PivotControl)()
            Return ReadPivotControls().Where(Function(control) control.Targets.Length > 0 AndAlso
                String.Equals(control.CacheId, id, StringComparison.Ordinal)).ToArray()
        End Function

        Private Sub ApplyPivotControlSelection(layout As ExcelPivotTableLayout, control As PivotControl, selection As Object(),
                                               dateSelection As ExcelPivotDateFilter)
            If control.IsTimeline Then
                Dim remaining = layout.DateFilters.Where(Function(filter) Not String.Equals(filter.Field,
                    control.SourceField, StringComparison.OrdinalIgnoreCase))
                layout.DateFilters = If(dateSelection Is Nothing, remaining, remaining.Append(dateSelection)).ToArray()
            Else
                Dim filter As New ExcelPivotReportFilter(control.SourceField, selection)
                Dim onAxis = layout.RowFields.Concat(layout.ColumnFields).Contains(control.SourceField, StringComparer.OrdinalIgnoreCase)
                If onAxis Then
                    layout.AxisFilters = layout.AxisFilters.Where(Function(item) Not String.Equals(item.Field, control.SourceField,
                        StringComparison.OrdinalIgnoreCase)).Append(filter).ToArray()
                ElseIf layout.ReportFilters.Any(Function(item) String.Equals(item.Field, control.SourceField, StringComparison.OrdinalIgnoreCase)) Then
                    layout.ReportFilters = layout.ReportFilters.Select(Function(item) If(String.Equals(item.Field, control.SourceField,
                        StringComparison.OrdinalIgnoreCase), filter, item)).ToArray()
                Else
                    Throw UnsupportedOperation("Changing a slicer whose source field is absent from the editable axes and report filters")
                End If
            End If
        End Sub

        Private Shared Sub SavePivotControlSelections(book As WorkbookPart, controls As PivotControl(), reports As PivotReport(),
                                                      axes As Dictionary(Of Integer, PivotAxis),
                                                      timelineDates As IReadOnlyDictionary(Of String, (First As DateTime, Last As DateTime)))
            For Each control In controls
                Dim report = reports.FirstOrDefault(Function(item)
                    Dim sheet = book.Workbook.Sheets.Elements(Of Sheet)().FirstOrDefault(Function(reference) String.Equals(reference.Name.Value,
                        item.Target.SheetName, StringComparison.OrdinalIgnoreCase))
                    Return sheet IsNot Nothing AndAlso control.Matches(sheet.SheetId.Value, item.Name)
                End Function)
                If report Is Nothing Then Throw New IO.InvalidDataException("A PivotTable control has no refreshed report.")
                Dim field = PivotFieldIndex(report.Fields, control.SourceField)
                If control.IsTimeline Then
                    Dim selection = report.Layout.DateFilters.FirstOrDefault(Function(filter) String.Equals(filter.Field, control.SourceField,
                        StringComparison.OrdinalIgnoreCase))
                    Dim node = control.Data.Element(PivotTimelineNamespace + "selection")
                    node?.Remove()
                    control.Data.SetAttributeValue("filterType", If(selection Is Nothing, "unknown", "dateBetween"))
                    control.Root.Element(PivotTimelineNamespace + "timelinePivotFilter")?.Remove()
                    control.Data.SetAttributeValue("singleRangeFilterState", Nothing)
                    If selection IsNot Nothing Then control.Data.AddFirst(TimelineRange("selection", selection.StartDate, selection.EndDate))
                    Dim groupedDates As PivotDateSource = Nothing
                    Dim dateAxis As PivotAxis = Nothing
                    Dim bounds As (Start As DateTime, Finish As DateTime)? = Nothing
                    If report.DateGroups.Sources.TryGetValue(field, groupedDates) Then
                        bounds = PivotTimelineBounds(groupedDates.Minimum, groupedDates.Maximum)
                    ElseIf report.NativeDateFields.TryGetValue(field, dateAxis) Then
                        Dim serials = dateAxis.Items.OfType(Of Double)().ToArray()
                        bounds = PivotTimelineBounds(PivotDateFromSerial(serials.Min(), report.Date1904), PivotDateFromSerial(serials.Max(), report.Date1904))
                    End If
                    Dim cachedBounds As (First As DateTime, Last As DateTime)
                    If Not bounds.HasValue AndAlso timelineDates.TryGetValue(control.SourceField, cachedBounds) Then
                        bounds = PivotTimelineBounds(cachedBounds.First, cachedBounds.Last)
                    End If
                    If bounds.HasValue Then
                        Dim range = control.Data.Element(PivotTimelineNamespace + "bounds")
                        If range Is Nothing Then Throw New IO.InvalidDataException("A PivotTable timeline cache lacks its date bounds.")
                        range.ReplaceWith(TimelineRange("bounds", bounds.Value.Start, bounds.Value.Finish))
                    End If
                Else
                    Dim filter = report.Filters.Concat(report.VisibleItems.Values).FirstOrDefault(Function(item) item.Field = field)
                    Dim axis As PivotAxis = Nothing
                    If Not axes.TryGetValue(field, axis) Then Throw New NotSupportedException("The refreshed report has no editable slicer field.")
                    Dim items As New XElement(PivotSlicerNamespace + "items", New XAttribute("count", axis.Items.Count))
                    For Each index In axis.Order
                        Dim element As New XElement(PivotSlicerNamespace + "i", New XAttribute("x", index))
                        If filter Is Nothing OrElse filter.Selection.Count = 0 OrElse filter.Selection.Contains(index) Then
                            element.Add(New XAttribute("s", 1))
                        End If
                        items.Add(element)
                    Next
                    If control.Data.Element(PivotSlicerNamespace + "items") IsNot Nothing Then
                        control.Data.Element(PivotSlicerNamespace + "items").ReplaceWith(items)
                    Else
                        control.Data.Add(items)
                    End If
                End If
                Dim part = book.GetPartById(control.Relationship)
                Using output = part.GetStream(FileMode.Create, FileAccess.Write)
                    control.Root.Save(output, SaveOptions.DisableFormatting)
                End Using
            Next
        End Sub

        Private NotInheritable Class PivotControl
            Friend Name As String
            Friend SourceField As String
            Friend IsTimeline As Boolean
            Friend Relationship As String
            Friend CacheId As String
            Friend Root As XElement
            Friend Data As XElement
            Friend Targets As (Sheet As UInteger?, Name As String)()

            Friend Function Matches(sheetId As UInteger, tableName As String) As Boolean
                Return Targets.Any(Function(item) item.Sheet.Value = sheetId AndAlso
                    String.Equals(item.Name, tableName, StringComparison.OrdinalIgnoreCase))
            End Function
        End Class

    End Class

End Namespace