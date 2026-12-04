Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly PivotNamespace As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Private Shared ReadOnly PivotRelationshipNamespace As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        Private Sub ValidatePivotReportArea(worksheet As WorksheetPart, report As PivotReport, oldBounds As ExcelRange,
                                            Optional replacing As PivotTablePart = Nothing)
            Dim bounds = report.Bounds
            Dim areas = PivotAreas(bounds, CUInt(report.Filters.Length), 1UI)
            Dim ownAreas = If(oldBounds Is Nothing, Array.Empty(Of ExcelRange)(), PivotAreas(oldBounds,
                If(replacing.PivotTableDefinition.Location.RowPageCount?.Value, 0UI),
                If(replacing.PivotTableDefinition.Location.ColumnsPerPage?.Value, 1UI)))
            If report.Source IsNot Nothing AndAlso report.SourceLink Is Nothing AndAlso String.Equals(report.Source.SheetName, bounds.SheetName, StringComparison.OrdinalIgnoreCase) AndAlso
                areas.Any(Function(area) IntersectsRange(report.Source, area)) Then
                Throw New ArgumentException("The PivotTable would overlap its source range.")
            End If
            If MergedCells(bounds.SheetName).Any(Function(item) areas.Any(Function(area) IntersectsRange(item, area))) OrElse
                worksheet.TableDefinitionParts.Any(Function(part) areas.Any(Function(area) IntersectsRange(
                    New ExcelRange(bounds.SheetName, CurrentTable(part).Reference.Value), area))) Then
                Throw New ArgumentException("The PivotTable would overlap an Excel table or merged cells.")
            End If
            If GroupedFormulaRanges(worksheet, bounds.SheetName, includeShared:=True).Any(
                Function(item) areas.Any(Function(area) IntersectsRange(item, area))) Then
                Throw New ArgumentException("The PivotTable would overlap a multi-cell formula.")
            End If
            For Each pivot In worksheet.PivotTableParts
                If pivot Is replacing Then Continue For
                Dim location = pivot.PivotTableDefinition.Location
                Dim current As New ExcelRange(bounds.SheetName, location.Reference.Value)
                If PivotAreas(current, If(location.RowPageCount?.Value, 0UI), If(location.ColumnsPerPage?.Value, 1UI)).
                    Any(Function(other) areas.Any(Function(area) IntersectsRange(other, area))) Then
                    Throw New ArgumentException("The PivotTable would overlap an existing PivotTable.")
                End If
            Next
            For Each entry In EnumerateWorksheetCells(GetSheetData(worksheet))
                Dim row = entry.RowIndex
                Dim column = entry.ColumnIndex
                If Not areas.Any(Function(area) CellIsInRange(row, column, area)) OrElse
                    ownAreas.Any(Function(area) CellIsInRange(row, column, area)) Then Continue For
                Dim cell = entry.Value
                If cell.CellValue IsNot Nothing OrElse cell.InlineString IsNot Nothing OrElse cell.CellFormula IsNot Nothing OrElse
                    cell.CellMetaIndex IsNot Nothing OrElse cell.ValueMetaIndex IsNot Nothing Then
                    Throw New ArgumentException("The PivotTable would overwrite existing worksheet data at " &
                        ExcelCell.LocalCellAddress(row, column) & ".")
                End If
            Next
        End Sub

        Private Shared Function PivotAreas(report As ExcelRange, pageRows As UInteger, pageColumns As UInteger) As ExcelRange()
            If pageRows = 0UI Then Return {report}
            Dim first = report.AddressStart
            Dim row = CLng(first.RowIndex) - pageRows - 1
            Dim column = CLng(first.ColumnIndex) + 2L * System.Math.Max(pageColumns, 1UI) - 1
            If row < 0 OrElse column >= 16384 Then Throw New ArgumentException("The report filters do not fit above the PivotTable.")
            Dim filters = New ExcelRange(New ExcelCell(first.SheetName, CInt(row), first.ColumnIndex, ExcelCell.ValueTypes.All),
                New ExcelCell(first.SheetName, first.RowIndex - 2, CInt(column), ExcelCell.ValueTypes.All))
            Return {report, filters}
        End Function

        Private Sub ApplyPivotReport(worksheet As WorksheetPart, existing As PivotTablePart, oldBounds As ExcelRange, report As PivotReport)
            ApplyPivotChanges({New PivotChange(worksheet, existing, oldBounds, report)})
        End Sub

        Private Sub ApplyPivotChanges(edits As IReadOnlyList(Of PivotChange), Optional sharedAxes As Dictionary(Of Integer, PivotAxis) = Nothing,
                                      Optional controls As PivotControl() = Nothing, Optional cacheExtensions As OpenXmlElement = Nothing,
                                      Optional prepareCharts As Action(Of WorkbookPart) = Nothing)
            Dim operations = edits.Select(
                Function(edit)
                    Dim sheet = edit.Worksheet
                    If If(sheet.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then
                        Throw UnsupportedOperation("Changing a PivotTable on a protected worksheet")
                    End If
                    Dim pivot = edit.Existing
                    Dim location = pivot?.PivotTableDefinition.Location
                    Dim areas = If(pivot Is Nothing, Array.Empty(Of ExcelRange)(), PivotAreas(edit.OldBounds,
                        If(location.RowPageCount?.Value, 0UI), If(location.ColumnsPerPage?.Value, 1UI)))
                    Return (SheetId:=WorkbookPart.GetIdOfPart(sheet), PivotId:=If(pivot Is Nothing, Nothing, sheet.GetIdOfPart(pivot)),
                        OldAreas:=areas, Report:=edit.Report)
                End Function).ToArray()
            Using changes As New StagedWorkbookChanges()
                changes.Add(Me,
                    Sub(book)
                        Dim modified As New HashSet(Of WorksheetPart)
                        For Each operation In operations
                            If operation.PivotId Is Nothing Then Continue For
                            Dim sheet = DirectCast(book.GetPartById(operation.SheetId), WorksheetPart)
                            RemovePivotParts(book, sheet, DirectCast(sheet.GetPartById(operation.PivotId), PivotTablePart))
                            ClearPivotDisplay(GetSheetData(sheet), operation.OldAreas)
                            modified.Add(sheet)
                        Next
                        Dim commonCache As (Id As UInteger, Part As PivotTableCacheDefinitionPart) = Nothing
                        Dim timelineDates As New Dictionary(Of String, (First As DateTime, Last As DateTime))(StringComparer.OrdinalIgnoreCase)
                        If sharedAxes IsNot Nothing Then
                            commonCache = WritePivotCache(book, operations(0).Report, sharedAxes, cacheExtensions)
                            Dim timeFields = If(controls, Array.Empty(Of PivotControl)()).Where(Function(control) control.IsTimeline).
                                Select(Function(control) control.SourceField).Distinct(StringComparer.OrdinalIgnoreCase).ToArray()
                            If timeFields.Length > 0 Then
                                Dim sharedCache = commonCache.Part.PivotCacheDefinition
                                Dim fields = sharedCache.CacheFields.Elements(Of CacheField)().ToArray()
                                Dim date1904 = If(book.Workbook.WorkbookProperties?.Date1904?.Value, False)
                                For Each name In timeFields
                                    Dim fieldIndex = PivotFieldIndex(operations(0).Report.Fields, name)
                                    timelineDates.Add(name, ReadPivotTimelineDates(fields(fieldIndex), date1904, rewriteItems:=True))
                                Next
                                sharedCache.Save()
                            End If
                        End If
                        For Each operation In operations
                            Dim report = operation.Report
                            If report Is Nothing Then Continue For
                            Dim sheet = DirectCast(book.GetPartById(operation.SheetId), WorksheetPart)
                            Dim cache = If(sharedAxes Is Nothing, WritePivotCache(book, report, report.Axes), commonCache)
                            WritePivotPart(sheet, report, cache.Id, cache.Part)
                            WritePivotDisplay(book, GetSheetData(sheet), report)
                            UpdateDimension(sheet.Worksheet, report.Target.SheetName,
                                report.Bounds.AddressEnd.RowIndex, report.Bounds.AddressEnd.ColumnIndex)
                            modified.Add(sheet)
                        Next
                        Dim reports = operations.Where(Function(operation) operation.Report IsNot Nothing).
                            Select(Function(operation) operation.Report).ToArray()
                        prepareCharts?.Invoke(book)
                        RefreshPivotCharts(book, reports)
                        If controls IsNot Nothing AndAlso controls.Length > 0 Then
                            SavePivotControlSelections(book, controls, reports, sharedAxes, timelineDates)
                        End If
                        For Each sheet In modified
                            SaveWorksheet(sheet.Worksheet, sheet)
                        Next
                    End Sub)
                changes.Apply()
            End Using
        End Sub

        Private Shared Sub ClearPivotDisplay(data As SheetData, areas As ExcelRange())
            For Each entry In EnumerateWorksheetCells(data)
                Dim row = entry.RowIndex
                Dim column = entry.ColumnIndex
                If Not areas.Any(Function(area) CellIsInRange(row, column, area)) Then Continue For
                Dim cell = entry.Value
                cell.CellFormula = Nothing
                cell.CellValue = Nothing
                cell.InlineString = Nothing
                cell.DataType = Nothing
                cell.CellMetaIndex = Nothing
                cell.ValueMetaIndex = Nothing
            Next
        End Sub

        Private NotInheritable Class PivotChange
            Friend ReadOnly Worksheet As WorksheetPart
            Friend ReadOnly Existing As PivotTablePart
            Friend ReadOnly OldBounds As ExcelRange
            Friend ReadOnly Report As PivotReport

            Friend Sub New(worksheet As WorksheetPart, existing As PivotTablePart, oldBounds As ExcelRange, report As PivotReport)
                Me.Worksheet = worksheet
                Me.Existing = existing
                Me.OldBounds = oldBounds
                Me.Report = report
            End Sub
        End Class

        Private Shared Sub RemovePivotParts(book As WorkbookPart, sheet As WorksheetPart, pivot As PivotTablePart)
            Dim cacheId = pivot.PivotTableDefinition.CacheId?.Value
            sheet.DeletePart(pivot)
            If Not cacheId.HasValue OrElse book.WorksheetParts.SelectMany(Function(item) item.PivotTableParts).
                Any(Function(item) Nullable.Equals(item.PivotTableDefinition.CacheId?.Value, cacheId)) Then Return
            Dim caches = book.Workbook.PivotCaches
            Dim entry = caches?.Elements(Of PivotCache)().SingleOrDefault(Function(item) Nullable.Equals(item.CacheId?.Value, cacheId))
            If entry Is Nothing Then Return
            book.DeletePart(entry.Id.Value)
            entry.Remove()
            If Not caches.HasChildren Then caches.Remove()
        End Sub

        Private Shared Function WritePivotCache(book As WorkbookPart, report As PivotReport, axes As Dictionary(Of Integer, PivotAxis),
                                                Optional extensions As OpenXmlElement = Nothing) As (Id As UInteger, Part As PivotTableCacheDefinitionPart)
            Dim caches = book.Workbook.PivotCaches
            If caches Is Nothing Then
                caches = New PivotCaches()
                book.Workbook.AddChild(caches)
            End If
            Dim cacheId = caches.Elements(Of PivotCache)().Select(Function(item) If(item.CacheId?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
            Dim cache = book.AddNewPart(Of PivotTableCacheDefinitionPart)()
            Dim records = cache.AddNewPart(Of PivotTableCacheRecordsPart)()
            Dim root = PivotCacheXml(report, cache.GetIdOfPart(records), axes)
            cache.PivotCacheDefinition = New PivotCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
            If report.ExternalCache IsNot Nothing Then
                cache.PivotCacheDefinition.EnableRefresh = DirectCast(report.ExternalCache.EnableRefresh?.Clone(), BooleanValue)
                cache.PivotCacheDefinition.BackgroundQuery = DirectCast(report.ExternalCache.BackgroundQuery?.Clone(), BooleanValue)
            End If
            If report.SourceLink IsNot Nothing Then
                Dim source = cache.PivotCacheDefinition.CacheSource.GetFirstChild(Of WorksheetSource)()
                source.Id = cache.AddExternalRelationship(PivotRelationshipNamespace.NamespaceName & "/externalLinkPath", report.SourceLink).Id
                If report.SourceName IsNot Nothing Then source.Sheet = report.Source.SheetName
            End If
            If extensions IsNot Nothing Then cache.PivotCacheDefinition.AppendChild(extensions.CloneNode(True))
            cache.PivotCacheDefinition.Save()
            WritePivotRecords(records, report, axes)
            caches.AppendChild(New PivotCache With {.CacheId = cacheId, .Id = book.GetIdOfPart(cache)})
            Return (cacheId, cache)
        End Function

        Private Shared Sub WritePivotPart(sheet As WorksheetPart, report As PivotReport, cacheId As UInteger, cache As PivotTableCacheDefinitionPart)
            Dim part = sheet.AddNewPart(Of PivotTablePart)()
            part.AddPart(cache)
            part.PivotTableDefinition = New PivotTableDefinition(PivotDefinitionXml(report, cacheId).ToString(SaveOptions.DisableFormatting))
            part.PivotTableDefinition.Save()
        End Sub

        Private Shared Function PivotCacheXml(report As PivotReport, recordsId As String, axes As Dictionary(Of Integer, PivotAxis)) As XElement
            Dim source As XElement
            If report.ExternalCache IsNot Nothing Then
                source = PivotElement("cacheSource", New XAttribute("type", "external"),
                    New XAttribute("connectionId", report.ExternalCache.CacheSource.ConnectionId.Value))
            Else
                Dim worksheet = If(report.SourceName Is Nothing,
                    PivotElement("worksheetSource", New XAttribute("sheet", report.Source.SheetName), New XAttribute("ref", WorksheetRuleAddress(report.Source))),
                    PivotElement("worksheetSource", New XAttribute("name", report.SourceName)))
                source = PivotElement("cacheSource", New XAttribute("type", "worksheet"), worksheet)
            End If
            Dim cache As XElement = PivotElement("pivotCacheDefinition",
                New XAttribute(XNamespace.Xmlns + "r", PivotRelationshipNamespace.NamespaceName),
                New XAttribute(PivotRelationshipNamespace + "id", recordsId),
                New XAttribute("recordCount", report.Values.GetUpperBound(0)),
                New XAttribute("createdVersion", 5), New XAttribute("refreshedVersion", 5), New XAttribute("minRefreshableVersion", 3),
                source)
            If report.RefreshOnOpen Then cache.Add(New XAttribute("refreshOnLoad", 1))
            Dim fields = PivotElement("cacheFields", New XAttribute("count", report.Fields.Length))
            For index = 0 To report.Fields.Length - 1
                Dim fieldIndex = index
                Dim calculated As PivotCalculatedField = Nothing
                If report.CalculatedFields.TryGetValue(index, calculated) Then
                    fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))), New XAttribute("numFmtId", 0),
                        New XAttribute("formula", calculated.Formula), New XAttribute("databaseField", 0)))
                    Continue For
                End If
                Dim numberGroup As PivotNumberField = Nothing
                If report.NumberGroups.TryGetValue(index, numberGroup) Then
                    fields.Add(PivotNumberGroupCacheField(report.Fields(index), index, numberGroup))
                    Continue For
                End If
                Dim manual As PivotItemGroupField = Nothing
                If report.ItemGroups.Fields.TryGetValue(index, manual) Then
                    Dim groupAxis As PivotAxis = Nothing
                    axes.TryGetValue(index, groupAxis)
                    fields.Add(PivotItemGroupCacheField(report, manual, groupAxis))
                    Continue For
                End If
                Dim derived As PivotDateField = Nothing
                Dim dates As PivotDateSource = Nothing
                If report.DateGroups.Fields.TryGetValue(index, derived) Then
                    dates = report.DateGroups.Sources(derived.Source)
                    fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))),
                        New XAttribute("numFmtId", 0), New XAttribute("databaseField", 0),
                        PivotElement("fieldGroup", New XAttribute("base", derived.Source),
                            PivotElement("rangePr", New XAttribute("groupBy", PivotDatePeriodToken(derived.Period)),
                                New XAttribute("startDate", PivotValueText(dates.Start)), New XAttribute("endDate", PivotValueText(dates.End)),
                                If(dates.FixedStart.HasValue, New XAttribute("autoStart", 0), Nothing),
                                If(dates.FixedEnd.HasValue, New XAttribute("autoEnd", 0), Nothing),
                                If(derived.DayInterval > 1, New XAttribute("groupInterval", derived.DayInterval), Nothing)),
                            PivotElement("groupItems", New XAttribute("count", derived.Labels.Length), derived.Labels.Select(AddressOf PivotValueXml)))))
                    Continue For
                End If
                If report.DateGroups.Sources.TryGetValue(index, dates) Then
                    fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))), New XAttribute("numFmtId", 14),
                        PivotElement("sharedItems", New XAttribute("containsSemiMixedTypes", 0), New XAttribute("containsNonDate", 0),
                            New XAttribute("containsDate", 1), New XAttribute("containsString", 0), New XAttribute("minDate", PivotValueText(dates.Minimum)),
                            New XAttribute("maxDate", PivotValueText(dates.Maximum)), New XAttribute("count", dates.Axis.Items.Count),
                            dates.Axis.Items.Select(AddressOf PivotValueXml)),
                        PivotElement("fieldGroup", New XAttribute("par", dates.Parent))))
                    Continue For
                End If
                Dim axis As PivotAxis = Nothing
                If report.NativeDateFields.TryGetValue(index, axis) Then
                    Dim dayItems = axis.Items.Select(Function(value) PivotDateTimeFromSerial(CDbl(value), report.Date1904)).ToArray()
                    fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))), New XAttribute("numFmtId", 14),
                        PivotElement("sharedItems", New XAttribute("containsSemiMixedTypes", 0), New XAttribute("containsNonDate", 0),
                            New XAttribute("containsDate", 1), New XAttribute("containsString", 0), New XAttribute("minDate", PivotValueText(dayItems.Min())),
                            New XAttribute("maxDate", PivotValueText(dayItems.Max())), New XAttribute("count", dayItems.Length),
                            dayItems.Select(Function(day) PivotValueXml(day)))))
                    Continue For
                End If
                If report.ItemGroups.Sources.TryGetValue(index, manual) Then
                    axis = manual.SourceItems
                Else
                    axes.TryGetValue(index, axis)
                End If
                Dim items = PivotElement("sharedItems")
                Dim kinds As New HashSet(Of String)(StringComparer.Ordinal)
                Dim numeric As Boolean = True
                For row = 1 To report.Values.GetUpperBound(0)
                    Dim value = report.Values(row, index)
                    Dim kind = PivotValueKind(value)
                    kinds.Add(kind)
                    If kind = "n" Then numeric = numeric AndAlso CDbl(value) = System.Math.Truncate(CDbl(value))
                Next
                If Not kinds.Contains("s") Then items.Add(New XAttribute("containsString", 0))
                If Not kinds.Any(Function(kind) kind <> "n") Then items.Add(New XAttribute("containsSemiMixedTypes", 0))
                If kinds.Contains("m") Then items.Add(New XAttribute("containsBlank", 1))
                If kinds.Contains("n") Then
                    items.Add(New XAttribute("containsNumber", 1))
                    If numeric Then items.Add(New XAttribute("containsInteger", 1))
                End If
                If kinds.Count > If(kinds.Contains("m"), 2, 1) Then items.Add(New XAttribute("containsMixedTypes", 1))
                If axis IsNot Nothing Then
                    items.Add(New XAttribute("count", axis.Items.Count), axis.Items.Select(
                        Function(value, itemIndex)
                            Dim element = PivotValueXml(value)
                            If PivotIsCalculatedItem(report, fieldIndex, itemIndex) Then element.Add(New XAttribute("f", 1))
                            Return element
                        End Function))
                End If
                fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))), New XAttribute("numFmtId", 0), items,
                    If(manual Is Nothing, Nothing, PivotElement("fieldGroup", New XAttribute("par", manual.Target)))))
            Next
            cache.Add(fields)
            If report.CalculatedItems.Length > 0 Then
                cache.Add(PivotElement("calculatedItems", New XAttribute("count", report.CalculatedItems.Length),
                    report.CalculatedItems.Select(AddressOf PivotCalculatedItemXml)))
            End If
            Return cache
        End Function

        Private Shared Sub WritePivotRecords(part As PivotTableCacheRecordsPart, report As PivotReport, axes As Dictionary(Of Integer, PivotAxis))
            Dim records = report.Values.GetUpperBound(0)
            Dim spreadsheet = PivotNamespace.NamespaceName
            Using stream = part.GetStream(FileMode.Create, FileAccess.Write),
                  writer = XmlWriter.Create(stream, New XmlWriterSettings With {.Encoding = New System.Text.UTF8Encoding(False)})
                writer.WriteStartElement("pivotCacheRecords", spreadsheet)
                writer.WriteAttributeString("count", XmlConvert.ToString(records))
                For row = 1 To records
                    writer.WriteStartElement("r", spreadsheet)
                    For index = 0 To report.SourceFieldCount - 1
                        Dim value = report.Values(row, index)
                        Dim axis As PivotAxis = Nothing
                        Dim dates As PivotDateSource = Nothing
                        Dim numberGroup As PivotNumberField = Nothing
                        Dim manual As PivotItemGroupField = Nothing
                        If report.NumberGroups.TryGetValue(index, numberGroup) Then
                            value = numberGroup.Raw(row)
                            axis = numberGroup.SourceItems
                        ElseIf report.ItemGroups.Sources.TryGetValue(index, manual) Then
                            axis = manual.SourceItems
                        ElseIf report.DateGroups.Sources.TryGetValue(index, dates) Then
                            axis = dates.Axis
                        ElseIf Not report.NativeDateFields.TryGetValue(index, axis) Then
                            axes.TryGetValue(index, axis)
                        End If
                        Dim kind = If(axis Is Nothing, PivotValueKind(value), "x")
                        Dim text = If(axis Is Nothing, PivotValueText(value), XmlConvert.ToString(axis.IndexOf(value)))
                        writer.WriteStartElement(kind, spreadsheet)
                        If text IsNot Nothing Then writer.WriteAttributeString("v", EncodeText(text))
                        writer.WriteEndElement()
                    Next
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
            End Using
        End Sub

        Private Shared Function PivotValueXml(value As Object) As XElement
            Dim text = PivotValueText(value)
            Return PivotElement(PivotValueKind(value), If(text Is Nothing, Nothing, New XAttribute("v", EncodeText(text))))
        End Function

        Private Shared Function PivotDefinitionXml(report As PivotReport, cacheId As UInteger) As XElement
            Dim layout = report.Layout
            Dim measuresOnly = report.ColumnFields.Length = 0 AndAlso report.Measures.Length > 1
            Dim location = PivotElement("location", New XAttribute("ref", WorksheetRuleAddress(report.Bounds)),
                New XAttribute("firstHeaderRow", If(measuresOnly, 0, 1)), New XAttribute("firstDataRow", report.FirstDataRow),
                New XAttribute("firstDataCol", report.FirstDataColumn))
            If report.Filters.Length > 0 Then
                location.Add(New XAttribute("rowPageCount", report.Filters.Length), New XAttribute("colPageCount", 1))
            End If
            Dim definition = PivotElement("pivotTableDefinition", New XAttribute("name", report.Name), New XAttribute("cacheId", cacheId),
                New XAttribute("dataCaption", "Values"), New XAttribute("rowHeaderCaption", EncodeText(layout.RowCaption)),
                New XAttribute("colHeaderCaption", EncodeText(layout.ColumnCaption)), New XAttribute("grandTotalCaption", EncodeText(layout.TotalCaption)),
                New XAttribute("createdVersion", 5), New XAttribute("updatedVersion", 5), New XAttribute("minRefreshableVersion", 3),
                New XAttribute("useAutoFormatting", 1), New XAttribute("applyWidthHeightFormats", 1), New XAttribute("indent", 0),
                New XAttribute("rowGrandTotals", If(layout.ShowGrandTotalColumns, 1, 0)),
                New XAttribute("colGrandTotals", If(layout.ShowGrandTotalRow, 1, 0)),
                New XAttribute("compact", If(layout.RowLayout = ExcelPivotRowLayout.Compact, 1, 0)),
                New XAttribute("compactData", If(layout.RowLayout = ExcelPivotRowLayout.Compact, 1, 0)),
                If(layout.RowLayout = ExcelPivotRowLayout.Outline, New XAttribute("outline", 1), Nothing),
                If(layout.RowLayout = ExcelPivotRowLayout.Outline, New XAttribute("outlineData", 1), Nothing), location)
            Dim fields = PivotElement("pivotFields", New XAttribute("count", report.Fields.Length))
            For index = 0 To report.Fields.Length - 1
                Dim fieldIndex = index
                Dim field = PivotElement("pivotField", New XAttribute("showAll", 0))
                Dim rowLevel = Array.IndexOf(report.RowFields, index)
                Dim columnLevel = Array.IndexOf(report.ColumnFields, index)
                Dim filter = report.Filters.FirstOrDefault(Function(item) item.Field = fieldIndex)
                Dim axis As PivotAxis = Nothing
                If report.Axes.TryGetValue(index, axis) Then
                    field.Add(New XAttribute("axis", If(rowLevel >= 0, "axisRow", If(columnLevel >= 0, "axisCol", "axisPage"))))
                    Dim subtotal = (rowLevel >= 0 AndAlso rowLevel < report.RowFields.Length - 1 AndAlso layout.ShowRowSubtotals) OrElse
                        (columnLevel >= 0 AndAlso columnLevel < report.ColumnFields.Length - 1 AndAlso layout.ShowColumnSubtotals)
                    If (rowLevel >= 0 AndAlso rowLevel < report.RowFields.Length - 1) OrElse
                        (columnLevel >= 0 AndAlso columnLevel < report.ColumnFields.Length - 1) Then
                        field.Add(New XAttribute("defaultSubtotal", If(subtotal, 1, 0)))
                        If subtotal AndAlso (columnLevel >= 0 OrElse layout.TabularRows) Then field.Add(New XAttribute("subtotalTop", 0))
                    End If
                    If layout.RowLayout <> ExcelPivotRowLayout.Compact Then field.Add(New XAttribute("compact", 0))
                    If layout.TabularRows AndAlso rowLevel >= 0 Then field.Add(New XAttribute("outline", 0))
                    Dim multiple = filter IsNot Nothing AndAlso filter.Selection.Count > 1
                    If multiple Then field.Add(New XAttribute("multipleItemSelectionAllowed", 1))
                    If report.DescendingFields.Contains(index) Then field.Add(New XAttribute("sortType", "descending"))
                    If report.ValueFilters.Any(Function(item) item.Field = fieldIndex) Then field.Add(New XAttribute("measureFilter", 1))
                    Dim visibility As PivotFilter = Nothing
                    report.VisibleItems.TryGetValue(index, visibility)
                    Dim selected = If(multiple, filter, visibility)
                    field.Add(PivotElement("items", New XAttribute("count", axis.Order.Length + 1),
                        axis.Order.Select(Function(item) PivotElement("item", New XAttribute("x", item),
                            If(PivotIsCalculatedItem(report, fieldIndex, item), New XAttribute("f", 1), Nothing),
                            If(selected IsNot Nothing AndAlso Not selected.Selection.Contains(item), New XAttribute("h", 1), Nothing))),
                        PivotElement("item", New XAttribute("t", "default"))))
                End If
                Dim dates As PivotDateSource = Nothing
                If report.DateGroups.Sources.TryGetValue(index, dates) Then
                    field.Add(New XAttribute("numFmtId", 14), PivotElement("items", New XAttribute("count", dates.Axis.Items.Count + 1),
                        Enumerable.Range(0, dates.Axis.Items.Count).Select(Function(item) PivotElement("item", New XAttribute("x", item))),
                        PivotElement("item", New XAttribute("t", "default"))))
                End If
                If report.CalculatedFields.ContainsKey(index) Then
                    field.Add(New XAttribute("dragToRow", 0), New XAttribute("dragToCol", 0), New XAttribute("dragToPage", 0),
                        New XAttribute("defaultSubtotal", 0))
                End If
                If report.Measures.Any(Function(measure) measure.Field = fieldIndex) Then field.Add(New XAttribute("dataField", 1))
                fields.Add(field)
            Next
            definition.Add(fields, PivotFieldListXml("rowFields", report.RowFields), PivotAxisItemsXml(report, isRow:=True))

            Dim columns = If(report.Measures.Length > 1, report.ColumnFields.Append(-2).ToArray(), report.ColumnFields)
            If columns.Length > 0 Then definition.Add(PivotFieldListXml("colFields", columns))
            definition.Add(PivotAxisItemsXml(report, isRow:=False))
            If report.Filters.Length > 0 Then
                definition.Add(PivotElement("pageFields", New XAttribute("count", report.Filters.Length),
                    report.Filters.Select(Function(filter) PivotElement("pageField", New XAttribute("fld", filter.Field), New XAttribute("hier", -1),
                        If(filter.Selection.Count = 1, New XAttribute("item", report.Axes(filter.Field).DisplayIndexes(filter.Selection.Single())), Nothing)))))
            End If
            definition.Add(PivotElement("dataFields", New XAttribute("count", report.Measures.Length),
                report.Measures.Select(Function(measure) PivotElement("dataField", New XAttribute("name", EncodeText(measure.Caption)),
                    New XAttribute("fld", measure.Field), New XAttribute("subtotal", PivotAggregationToken(measure.Aggregation)),
                    New XAttribute("baseField", System.Math.Max(measure.BaseField, 0)),
                    New XAttribute("baseItem", If(measure.Display = ExcelPivotValueDisplay.DifferenceFromPrevious, 1048828, 0)),
                    If(measure.Display = ExcelPivotValueDisplay.Normal, Nothing, New XAttribute("showDataAs", PivotDisplayToken(measure.Display))),
                    If(PivotValueNumberFormat(measure).HasValue, New XAttribute("numFmtId", PivotValueNumberFormat(measure).Value), Nothing)))))
            If layout.StyleName IsNot Nothing Then
                definition.Add(PivotElement("pivotTableStyleInfo", New XAttribute("name", EncodeText(layout.StyleName)),
                    New XAttribute("showRowHeaders", 1), New XAttribute("showColHeaders", 1),
                    New XAttribute("showRowStripes", 0), New XAttribute("showColStripes", 0), New XAttribute("showLastColumn", 1)))
            End If
            Dim filters As New List(Of XElement)
            For Each item In report.DateFilters
                Dim spreadsheet2010 As XNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
                filters.Add(PivotElement("filter", New XAttribute("fld", item.Field), New XAttribute("type", "dateBetween"),
                    New XAttribute("evalOrder", -1), New XAttribute("id", filters.Count + 1), New XAttribute("name", EncodeText(report.Fields(item.Field))),
                    PivotElement("autoFilter", New XAttribute("ref", "A1"), PivotElement("filterColumn", New XAttribute("colId", 0),
                        PivotElement("customFilters", New XAttribute("and", 1),
                            PivotElement("customFilter", New XAttribute("operator", "greaterThanOrEqual"), New XAttribute("val", item.Start)),
                            PivotElement("customFilter", New XAttribute("operator", "lessThanOrEqual"), New XAttribute("val", item.Finish))))),
                    PivotElement("extLst", PivotElement("ext", New XAttribute("uri", "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"),
                        New XElement(spreadsheet2010 + "pivotFilter", New XAttribute("useWholeDay", 1))))))
            Next
            For Each item In report.ValueFilters
                Dim rule = item.Rule
                Dim type = "count"
                Dim criterion As XElement
                If rule.Comparison.HasValue Then
                    type = "value" & rule.Comparison.ToString()
                    criterion = PivotValueComparisonXml(rule)
                Else
                    If rule.Ranking.HasValue Then type = ExcelStyleToken(rule.Ranking.ToString())
                    Dim threshold = If(rule.Ranking.HasValue, rule.Value, rule.Count)
                    criterion = PivotElement("top10", New XAttribute("val", threshold), New XAttribute("filterVal", threshold),
                        If(rule.TakeLowest, New XAttribute("top", 0), Nothing),
                        If(rule.Ranking.HasValue AndAlso rule.Ranking.Value = ExcelPivotRanking.Percent, New XAttribute("percent", 1), Nothing))
                End If
                filters.Add(PivotElement("filter", New XAttribute("fld", item.Field), New XAttribute("type", type),
                    New XAttribute("evalOrder", filters.Count - 1), New XAttribute("id", filters.Count + 1),
                    New XAttribute("iMeasureFld", item.Measure), PivotElement("autoFilter", New XAttribute("ref", "A1"),
                        PivotElement("filterColumn", New XAttribute("colId", 0), criterion))))
            Next
            If filters.Count > 0 Then definition.Add(PivotElement("filters", New XAttribute("count", filters.Count), filters))
            If measuresOnly Then
                definition.Add(PivotElement("extLst", PivotElement("ext",
                    New XAttribute("uri", "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"),
                    New XAttribute(XNamespace.Xmlns + "x14", PivotSlicerNamespace.NamespaceName),
                    New XElement(PivotSlicerNamespace + "pivotTableDefinition", New XAttribute("hideValuesRow", 1)))))
            End If
            Return definition
        End Function

        Private Shared Function PivotValueComparisonXml(rule As ExcelPivotValueFilter) As XElement
            Dim operators = PivotValueComparisonOperators(rule.Comparison.Value)
            Dim comparison = PivotElement("customFilters",
                If(rule.Comparison.Value = ExcelRuleOperator.Between, New XAttribute("and", 1), Nothing),
                PivotElement("customFilter", New XAttribute("operator", operators(0)), New XAttribute("val", rule.Value)))
            If rule.UpperValue.HasValue Then
                comparison.Add(PivotElement("customFilter", New XAttribute("operator", operators(1)), New XAttribute("val", rule.UpperValue.Value)))
            End If
            Return comparison
        End Function

        Private Shared Function PivotValueComparisonOperators(comparison As ExcelRuleOperator) As String()
            Select Case comparison
                Case ExcelRuleOperator.Between : Return {"greaterThanOrEqual", "lessThanOrEqual"}
                Case ExcelRuleOperator.NotBetween : Return {"lessThan", "greaterThan"}
                Case Else : Return {ExcelStyleToken(comparison.ToString())}
            End Select
        End Function

        Private Shared Function PivotFieldListXml(name As String, fields As Integer()) As XElement
            Return PivotElement(name, New XAttribute("count", fields.Length),
                fields.Select(Function(field) PivotElement("field", New XAttribute("x", field))))
        End Function

        Private Shared Function PivotAxisItemsXml(report As PivotReport, isRow As Boolean) As XElement
            Dim fields = If(isRow, report.RowFields, report.ColumnFields)
            Dim bands = If(isRow, report.RowBands, report.ColumnBands)
            Dim measures = If(isRow, 1, report.Measures.Length)
            Dim items = PivotElement(If(isRow, "rowItems", "colItems"), New XAttribute("count", bands.Length * measures))
            For Each band In bands
                For measureIndex = 0 To measures - 1
                    Dim item = PivotElement("i")
                    If measureIndex > 0 Then item.Add(New XAttribute("i", measureIndex))
                    If band.Path.Length = 0 AndAlso fields.Length > 0 Then
                        item.Add(New XAttribute("t", "grand"), PivotElement("x"))
                    Else
                        Dim subtotal = band.Path.Length < fields.Length
                        If subtotal AndAlso (Not isRow OrElse report.Layout.TabularRows) Then item.Add(New XAttribute("t", "default"))
                        For level = 0 To band.Path.Length - 1
                            item.Add(PivotElement("x", New XAttribute("v", report.Axes(fields(level)).DisplayIndexes(band.Path(level)))))
                        Next
                        If measures > 1 AndAlso Not subtotal Then item.Add(PivotElement("x", New XAttribute("v", measureIndex)))
                    End If
                    items.Add(item)
                Next
            Next
            Return items
        End Function

        Private Shared Function PivotDisplayToken(display As ExcelPivotValueDisplay) As String
            Select Case display
                Case ExcelPivotValueDisplay.PercentOfGrandTotal : Return "percentOfTotal"
                Case ExcelPivotValueDisplay.PercentOfRowTotal : Return "percentOfRow"
                Case ExcelPivotValueDisplay.PercentOfColumnTotal : Return "percentOfCol"
                Case ExcelPivotValueDisplay.RunningTotal : Return "runTotal"
                Case ExcelPivotValueDisplay.DifferenceFromPrevious : Return "difference"
                Case Else : Return "normal"
            End Select
        End Function

        Private Shared Function IsPivotPercentage(display As ExcelPivotValueDisplay) As Boolean
            Return display = ExcelPivotValueDisplay.PercentOfGrandTotal OrElse display = ExcelPivotValueDisplay.PercentOfRowTotal OrElse
                display = ExcelPivotValueDisplay.PercentOfColumnTotal
        End Function

        Private Shared Function PivotValueNumberFormat(measure As PivotMeasure) As UInteger?
            Return If(measure.CustomNumberFormatId, If(IsPivotPercentage(measure.Display), CType(10UI, UInteger?), Nothing))
        End Function

        Private Shared Function PivotAggregationToken(aggregation As ExcelPivotAggregation) As String
            Select Case aggregation
                Case ExcelPivotAggregation.CountNumbers : Return "countNums"
                Case ExcelPivotAggregation.Minimum : Return "min"
                Case ExcelPivotAggregation.Maximum : Return "max"
                Case Else : Return ExcelStyleToken(aggregation.ToString())
            End Select
        End Function

        Private Shared Function PivotElement(name As String, ParamArray content As Object()) As XElement
            Return New XElement(PivotNamespace + name, content)
        End Function

        Private Sub WritePivotDisplay(book As WorkbookPart, data As SheetData, report As PivotReport)
            Dim first = report.Target
            Dim last = report.Bounds.AddressEnd
            Dim rows(last.RowIndex - first.RowIndex) As Row
            Dim existingRows = EnumerateWorksheetRows(data).ToArray()
            Dim existingIndex As Integer
            For index = first.RowIndex To last.RowIndex
                While existingIndex < existingRows.Length AndAlso existingRows(existingIndex).Index < index
                    existingIndex += 1
                End While
                Dim nextRow = If(existingIndex < existingRows.Length, existingRows(existingIndex).Value, Nothing)
                Dim row = If(existingIndex < existingRows.Length AndAlso existingRows(existingIndex).Index = index,
                    nextRow, data.InsertBefore(New Row With {.RowIndex = CUInt(index + 1)}, nextRow))
                If row.RowIndex Is Nothing Then row.RowIndex = CUInt(index + 1)
                rows(index - first.RowIndex) = row
            Next
            For index = 0 To report.Filters.Length - 1
                Dim filter = report.Filters(index)
                Dim rowIndex = first.RowIndex - report.Filters.Length - 1 + index
                Dim row = FindRow(data, rowIndex, True)
                If row.RowIndex Is Nothing Then row.RowIndex = CUInt(rowIndex + 1)
                WritePivotCell(row, first.ColumnIndex, report.Fields(filter.Field))
                Dim selection As Object = "(All)"
                If filter.Selection.Count > 1 Then selection = "(Multiple Items)"
                If filter.Selection.Count = 1 Then selection = If(report.Axes(filter.Field).Items(filter.Selection.Single()), "(blank)")
                WritePivotCell(row, first.ColumnIndex + 1, selection)
            Next

            WritePivotHeaders(rows, report)
            Dim displayRows = report.RowBands.Select(Function(band, index) (Band:=band, Offset:=index)).
                ToDictionary(Function(item) item.Band, Function(item) report.FirstDataRow + item.Offset)
            Dim displayColumns = report.ColumnBands.Select(Function(band, index) (Band:=band, Offset:=index)).
                ToDictionary(Function(item) item.Band, Function(item) first.ColumnIndex + report.FirstDataColumn + item.Offset * report.Measures.Length)
            Dim styles As Stylesheet = Nothing
            Dim valueStyles As New Dictionary(Of (Style As UInteger, Format As UInteger), UInteger)
            For Each entry In PivotDisplayEntries(report)
                Dim row As Integer
                Dim column As Integer
                If Not displayRows.TryGetValue(entry.Key.Row, row) OrElse Not displayColumns.TryGetValue(entry.Key.Column, column) Then Continue For
                Dim measure = report.Measures(entry.Key.Measure)
                Dim value = PivotDisplayedValue(report, entry.Key.Row, entry.Key.Column, entry.Key.Measure, entry.Value)
                Dim cell = WritePivotCell(rows(row), column + entry.Key.Measure, value)
                Dim numberFormat = PivotValueNumberFormat(measure)
                If Not numberFormat.HasValue Then Continue For
                If styles Is Nothing Then
                    Dim part = If(book.WorkbookStylesPart, book.AddNewPart(Of WorkbookStylesPart)())
                    If part.Stylesheet Is Nothing Then part.Stylesheet = New Stylesheet()
                    styles = part.Stylesheet
                    InitializeCellFormats(styles)
                End If
                Dim original = If(cell.StyleIndex?.Value, 0UI)
                Dim index As UInteger
                Dim key = (Style:=original, Format:=numberFormat.Value)
                If Not valueStyles.TryGetValue(key, index) Then
                    Dim format = DirectCast(styles.CellFormats.Elements(Of CellFormat)().ElementAt(CInt(original)).CloneNode(True), CellFormat)
                    format.NumberFormatId = key.Format
                    format.ApplyNumberFormat = True
                    index = WorksheetStyleTransfer.AppendStyleRecord(styles.CellFormats, format)
                    valueStyles.Add(key, index)
                End If
                cell.StyleIndex = index
            Next
            If styles IsNot Nothing Then styles.Save()
        End Sub

        Private Sub WritePivotHeaders(rows As Row(), report As PivotReport)
            Dim firstColumn = report.Target.ColumnIndex
            Dim firstDataColumn = firstColumn + report.FirstDataColumn
            Dim headerRow = report.FirstDataRow - 1
            If report.Layout.RowLayout <> ExcelPivotRowLayout.Compact Then
                For level = 0 To report.RowFields.Length - 1
                    WritePivotCell(rows(headerRow), firstColumn + level, report.Fields(report.RowFields(level)))
                Next
            Else
                WritePivotCell(rows(headerRow), firstColumn, report.Layout.RowCaption)
            End If

            If report.ColumnFields.Length = 0 Then
                For measureIndex = 0 To report.Measures.Length - 1
                    WritePivotCell(rows(headerRow), firstDataColumn + measureIndex, report.Measures(measureIndex).Caption)
                Next
            Else
                If report.Measures.Length = 1 Then WritePivotCell(rows(0), firstColumn, report.Measures(0).Caption)
                If report.Layout.RowLayout = ExcelPivotRowLayout.Outline Then
                    Dim heading = report.ColumnFields.Select(Function(field) report.Fields(field))
                    If report.Measures.Length > 1 Then heading = heading.Append("Values")
                    Dim headingColumn = firstDataColumn
                    For Each caption In heading.Take(report.Bounds.AddressEnd.ColumnIndex - firstDataColumn + 1)
                        WritePivotCell(rows(0), headingColumn, caption)
                        headingColumn += 1
                    Next
                Else
                    WritePivotCell(rows(0), firstDataColumn, report.Layout.ColumnCaption)
                End If
                Dim previous As PivotBand = Nothing
                For index = 0 To report.ColumnBands.Length - 1
                    Dim band = report.ColumnBands(index)
                    Dim column = firstDataColumn + index * report.Measures.Length
                    Dim sharedDepth = PivotSharedPrefix(previous, band)
                    For level = sharedDepth To band.Path.Length - 1
                        Dim label = PivotBandLabel(report, report.ColumnFields, band, level)
                        WritePivotCell(rows(level + 1), column, label)
                    Next
                    If band.Path.Length = 0 Then
                        WritePivotCell(rows(1), column, report.Layout.TotalCaption)
                    ElseIf band.Path.Length < report.ColumnFields.Length Then
                        WritePivotCell(rows(band.Path.Length), column, Convert.ToString(PivotBandLabel(report, report.ColumnFields,
                            band, band.Path.Length - 1), Globalization.CultureInfo.InvariantCulture) & " Total")
                    End If
                    If report.Measures.Length > 1 Then
                        For measureIndex = 0 To report.Measures.Length - 1
                            WritePivotCell(rows(headerRow), column + measureIndex, report.Measures(measureIndex).Caption)
                        Next
                    End If
                    previous = band
                Next
            End If

            Dim previousRow As PivotBand = Nothing
            For index = 0 To report.RowBands.Length - 1
                Dim band = report.RowBands(index)
                Dim row = rows(report.FirstDataRow + index)
                If band.Path.Length = 0 Then
                    If report.ValueFilters.Length = 0 OrElse report.Results.Count > 0 Then WritePivotCell(row, firstColumn, report.Layout.TotalCaption)
                ElseIf report.Layout.RowLayout <> ExcelPivotRowLayout.Compact Then
                    Dim sharedDepth = PivotSharedPrefix(previousRow, band)
                    For level = sharedDepth To band.Path.Length - 1
                        WritePivotCell(row, firstColumn + level, PivotBandLabel(report, report.RowFields, band, level))
                    Next
                    If report.Layout.TabularRows AndAlso band.Path.Length < report.RowFields.Length Then
                        Dim level = band.Path.Length - 1
                        WritePivotCell(row, firstColumn + level, Convert.ToString(PivotBandLabel(report, report.RowFields, band, level),
                            Globalization.CultureInfo.InvariantCulture) & " Total")
                    End If
                Else
                    WritePivotCell(row, firstColumn, PivotBandLabel(report, report.RowFields, band, band.Path.Length - 1))
                End If
                previousRow = band
            Next
        End Sub

        Private Shared Function PivotSharedPrefix(previous As PivotBand, current As PivotBand) As Integer
            If previous Is Nothing Then Return 0
            Dim prefix = 0
            While prefix < previous.Path.Length AndAlso prefix < current.Path.Length AndAlso previous.Path(prefix) = current.Path(prefix)
                prefix += 1
            End While
            Return prefix
        End Function

        Private Shared Function PivotBandLabel(report As PivotReport, fields As Integer(), band As PivotBand, level As Integer) As Object
            Return If(report.Axes(fields(level)).Items(band.Path(level)), "(blank)")
        End Function

        Private Shared Iterator Function PivotDisplayEntries(report As PivotReport) As IEnumerable(Of KeyValuePair(Of (Row As PivotBand, Column As PivotBand, Measure As Integer), PivotAggregate))
            For Each entry In report.Results
                Yield entry
            Next
            For index = 0 To report.Measures.Length - 1
                Dim measure = report.Measures(index)
                If measure.Display = ExcelPivotValueDisplay.Normal AndAlso Not report.CalculatedFields.ContainsKey(measure.Field) Then Continue For
                For Each row In report.RowBands
                    For Each column In report.ColumnBands
                        Dim key = (row, column, index)
                        If Not report.Results.ContainsKey(key) Then
                            Yield New KeyValuePair(Of (Row As PivotBand, Column As PivotBand, Measure As Integer), PivotAggregate)(key, Nothing)
                        End If
                    Next
                Next
            Next
        End Function

        Private Shared Function PivotDisplayedValue(report As PivotReport, row As PivotBand, column As PivotBand, measureIndex As Integer,
                                                    aggregate As PivotAggregate) As Object
            Dim measure = report.Measures(measureIndex)
            Dim value = PivotMeasureValue(report, row, column, measure, aggregate)
            If measure.Display = ExcelPivotValueDisplay.Normal OrElse TypeOf value Is FormulaError Then Return value
            If Not IsPivotPercentage(measure.Display) Then Return PivotRelativeValue(report, row, column, measureIndex, value)
            Dim totalRow = If(measure.Display = ExcelPivotValueDisplay.PercentOfRowTotal, row, report.AllRows.Root)
            Dim totalColumn = If(measure.Display = ExcelPivotValueDisplay.PercentOfColumnTotal, column, report.AllColumns.Root)
            Dim total As PivotAggregate = Nothing
            report.Results.TryGetValue((totalRow, totalColumn, measureIndex), total)
            Dim denominator = PivotMeasureValue(report, totalRow, totalColumn, measure, total)
            If TypeOf denominator Is FormulaError Then Return denominator
            If CDbl(denominator) = 0 Then Return New FormulaError("#DIV/0!")
            Return CDbl(value) / CDbl(denominator)
        End Function

        Private Shared Function PivotRelativeValue(report As PivotReport, row As PivotBand, column As PivotBand, measureIndex As Integer,
                                                   value As Object) As Object
            Dim measure = report.Measures(measureIndex)
            Dim byRow = Array.IndexOf(report.RowFields, measure.BaseField) >= 0
            Dim band = If(byRow, row, column)
            If band.Path.Length = 0 Then Return Nothing
            Dim root = If(byRow, report.AllRows.Root, report.AllColumns.Root)
            Dim axis = report.Axes(measure.BaseField)
            Dim members = axis.Order.Where(Function(item) root.Children.ContainsKey(item)).ToArray()
            Dim position = Array.IndexOf(members, band.Path(0))
            Dim difference = measure.Display = ExcelPivotValueDisplay.DifferenceFromPrevious
            If difference AndAlso position = 0 Then Return Nothing
            Dim accumulated As Double
            For index = If(difference, position - 1, 0) To If(difference, position - 1, position)
                Dim sibling = root.Children(members(index))
                Dim result As PivotAggregate = Nothing
                If Not report.Results.TryGetValue((If(byRow, sibling, row), If(byRow, column, sibling), measureIndex), result) Then Continue For
                Dim item = PivotMeasureValue(report, If(byRow, sibling, row), If(byRow, column, sibling), measure, result)
                If TypeOf item Is FormulaError Then Return item
                accumulated += CDbl(item)
            Next
            Return If(difference, CDbl(value) - accumulated, accumulated)
        End Function

        Private Function WritePivotCell(row As Row, columnIndex As Integer, value As Object) As Cell
            Dim rowIndex = CInt(row.RowIndex.Value) - 1
            Dim cell = FindCell(row, rowIndex, columnIndex, True)
            If TypeOf value Is FormulaError Then
                cell.DataType = CellValues.Error
                cell.CellValue = New CellValue(DirectCast(value, FormulaError).Code)
                Return cell
            End If
            Dim payload = CreateCellPayload(value)
            cell.DataType = payload.DataType
            cell.CellValue = DirectCast(payload.CellValue?.CloneNode(True), CellValue)
            cell.InlineString = DirectCast(payload.InlineString?.CloneNode(True), InlineString)
            Return cell
        End Function

    End Class

End Namespace