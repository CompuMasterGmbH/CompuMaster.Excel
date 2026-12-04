Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports TimelineDrawing = DocumentFormat.OpenXml.Office2013.Drawing.TimeSlicer.TimeSlicer
Imports X15 = DocumentFormat.OpenXml.Office2013.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Creates a worksheet timeline connected to a local classic PivotTable.</summary>
        ''' <param name="reportSheetName">Name of the worksheet containing the PivotTable.</param>
        ''' <param name="pivotTableName">Name of the connected PivotTable.</param>
        ''' <param name="sourceField">Date field in the source cache, such as the base field of a calendar group.</param>
        ''' <param name="anchor">Rectangle on the worksheet that will contain the timeline.</param>
        ''' <param name="name">Unique workbook name for the timeline cache and view.</param>
        ''' <param name="caption">Visible caption, or null to display the source field name.</param>
        ''' <remarks>Preserves the current date-range filter and starts in month view.</remarks>
        Public Sub AddPivotTimeline(reportSheetName As String, pivotTableName As String, sourceField As String,
                                    anchor As ExcelRange, name As String, Optional caption As String = Nothing)
            ValidateDrawingRange(anchor)
            ValidateEditableDefinedName(name)
            If caption IsNot Nothing Then XmlConvert.VerifyXmlChars(caption)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(reportSheetName)
                Dim target = GetWorksheetPart(anchor.SheetName)
                ValidatePivotControlTarget(target, name)

                Dim pivot = RequireWorksheetPivot(worksheet, pivotTableName)
                Dim layout = ReadEditablePivotLayout(reportSheetName, pivot)
                Dim cache = pivot.PivotTableCacheDefinitionPart.PivotCacheDefinition
                Dim fields = cache.CacheFields.Elements(Of CacheField)().ToArray()
                Dim fieldNames = fields.Select(Function(field) DecodeText(field.Name.Value)).ToArray()
                Dim fieldIndex = PivotFieldIndex(fieldNames, sourceField)
                Dim fieldName = fieldNames(fieldIndex)
                Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
                If fields(fieldIndex).GetFirstChild(Of SharedItems)()?.ChildElements.Any(Function(item) item.LocalName = "n") = True Then
                    ValidatePivotTimelineSourceDates(cache, fieldIndex)
                End If
                Dim dates = ReadPivotTimelineDates(fields(fieldIndex), date1904, rewriteItems:=False)
                Dim bounds = PivotTimelineBounds(dates.First, dates.Last)
                Dim selection = layout.DateFilters.SingleOrDefault(
                    Function(filter) String.Equals(filter.Field, fieldName, StringComparison.OrdinalIgnoreCase))
                Dim reportId = WorkbookPart.GetIdOfPart(worksheet)
                Dim targetId = WorkbookPart.GetIdOfPart(target)
                Dim pivotId = worksheet.GetIdOfPart(pivot)
                Dim sheetId = WorkbookSheets().Single(Function(sheet) sheet.Id.Value = reportId).SheetId.Value
                Dim reportName = pivot.PivotTableDefinition.Name.Value
                If LinkedPivotControls(pivot.PivotTableCacheDefinitionPart).Any(Function(item) item.IsTimeline AndAlso
                    item.Matches(sheetId, reportName) AndAlso String.Equals(item.SourceField, fieldName, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("This PivotTable already has a timeline for the date field.", NameOf(sourceField))
                End If

                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim report = DirectCast(book.GetPartById(reportId), WorksheetPart)
                            Dim pivotCache = DirectCast(report.GetPartById(pivotId), PivotTablePart).PivotTableCacheDefinitionPart.PivotCacheDefinition
                            ReadPivotTimelineDates(pivotCache.CacheFields.Elements(Of CacheField)().ElementAt(fieldIndex), date1904, rewriteItems:=True)
                            Dim compatibilityId = EnsurePivotControlCacheId(book, pivotCache)
                            pivotCache.Save()
                            WriteNewTimelineCache(book, name, fieldName, sheetId, reportName, compatibilityId, bounds.Start, bounds.Finish, selection)
                            Dim viewSheet = DirectCast(book.GetPartById(targetId), WorksheetPart)
                            WriteTimelineView(viewSheet, name, If(caption, fieldName), If(selection?.StartDate, bounds.Start))
                            AddPivotControlDrawing(viewSheet, anchor, name, New TimelineDrawing With {.Name = name}, "tsle", TimelineDrawingNamespace)
                            SaveWorksheet(viewSheet.Worksheet, viewSheet)
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        Private Sub ValidatePivotTimelineSourceDates(cache As PivotCacheDefinition, fieldIndex As Integer)
            Dim source = cache.CacheSource.GetFirstChild(Of WorksheetSource)()
            Dim bounds = If(String.IsNullOrEmpty(source.Name?.Value), New ExcelRange(source.Sheet?.Value, source.Reference?.Value),
                            ResolvePivotTableSource(source.Name.Value))
            Dim column = bounds.AddressStart.ColumnIndex + fieldIndex
            If column > bounds.AddressEnd.ColumnIndex Then Throw UnsupportedOperation("Adding a timeline to a non-source date field")
            For row = bounds.AddressStart.RowIndex + 1 To bounds.AddressEnd.RowIndex
                Dim cell = GetCell(bounds.SheetName, row, column)
                If cell?.CellValue Is Nothing AndAlso cell?.InlineString Is Nothing Then Continue For
                If If(cell.DataType?.Value, CellValues.Number) <> CellValues.Date AndAlso
                   Not IsCalendarNumberFormat(LookupCellFormat(bounds.SheetName, row, column)) Then
                    Throw UnsupportedOperation("Adding a timeline to values that are not formatted as dates")
                End If
            Next
        End Sub

        Private Shared Function ReadPivotTimelineDates(field As CacheField, date1904 As Boolean, rewriteItems As Boolean) As (First As DateTime, Last As DateTime)
            Dim items = field.GetFirstChild(Of SharedItems)()
            If items Is Nothing Then Throw New NotSupportedException("A PivotTable timeline needs cached date field items.")
            Dim earliest = DateTime.MaxValue
            Dim latest = DateTime.MinValue
            For Each item In items.ChildElements.ToArray()
                If item.LocalName = "m" Then Continue For
                Dim dateValue As DateTime
                If item.LocalName = "n" Then
                    Dim serial = XmlConvert.ToDouble(PivotAttributeValue(item, "v"))
                    If (Not date1904 AndAlso (serial < 1 OrElse (serial >= 60 AndAlso serial < 61))) OrElse
                       Double.IsNaN(serial) OrElse Double.IsInfinity(serial) Then Throw New NotSupportedException("The timeline contains an unrepresentable Excel date.")
                    dateValue = DateTime.FromOADate(serial + If(date1904, 1462, If(serial < 60, 1, 0)))
                    If rewriteItems Then items.ReplaceChild(New DateTimeItem With {.Val = dateValue}, item)
                ElseIf item.LocalName = "d" Then
                    dateValue = XmlConvert.ToDateTime(PivotAttributeValue(item, "v"), XmlDateTimeSerializationMode.Unspecified)
                Else
                    Throw New NotSupportedException("A PivotTable timeline requires date values and optional blanks.")
                End If
                If dateValue < earliest Then earliest = dateValue
                If dateValue > latest Then latest = dateValue
            Next
            If latest = DateTime.MinValue Then Throw New NotSupportedException("A PivotTable timeline needs at least one date value.")
            If rewriteItems Then
                items.ContainsDate = True
                items.ContainsNonDate = False
                items.ContainsString = False
                items.ContainsNumber = Nothing
                items.ContainsInteger = Nothing
                items.ContainsSemiMixedTypes = items.ChildElements.Any(Function(item) item.LocalName = "m")
                items.MinDate = earliest
                items.MaxDate = latest
                If If(field.NumberFormatId?.Value, 0UI) = 0UI Then field.NumberFormatId = 14UI
            End If
            Return (earliest, latest)
        End Function

        Private Shared Sub WriteNewTimelineCache(book As WorkbookPart, name As String, fieldName As String,
                                                 sheetId As UInteger, reportName As String, compatibilityId As UInteger,
                                                 start As DateTime, finish As DateTime, selection As ExcelPivotDateFilter)
            Dim ns = PivotTimelineNamespace
            Dim root As New XElement(ns + "timelineCacheDefinition", New XAttribute("name", name), New XAttribute("sourceName", fieldName),
                New XElement(ns + "pivotTables", New XElement(ns + "pivotTable", New XAttribute("tabId", sheetId), New XAttribute("name", reportName))),
                New XElement(ns + "state", New XAttribute("minimalRefreshVersion", 6), New XAttribute("lastRefreshVersion", 6),
                    New XAttribute("pivotCacheId", compatibilityId), New XAttribute("filterType", If(selection Is Nothing, "unknown", "dateBetween")),
                    If(selection Is Nothing, Nothing, TimelineRange("selection", selection.StartDate, selection.EndDate)),
                    TimelineRange("bounds", start, finish)))
            Dim part = book.AddNewPart(Of TimeLineCachePart)()
            part.TimelineCacheDefinition = New X15.TimelineCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
            part.TimelineCacheDefinition.Save()
            RegisterPivotControlCache(book, part, name, timeline:=True)
        End Sub

        Private Shared Function PivotTimelineBounds(first As DateTime, last As DateTime) As (Start As DateTime, Finish As DateTime)
            Dim finish = If(last.Year < 9999, New DateTime(last.Year + 1, 1, 1), DateTime.MaxValue.Date)
            Return (New DateTime(first.Year, 1, 1), finish)
        End Function

        Private Shared Function TimelineRange(name As String, start As DateTime, finish As DateTime) As XElement
            Return New XElement(PivotTimelineNamespace + name,
                New XAttribute("startDate", PivotValueText(start)), New XAttribute("endDate", PivotValueText(finish)))
        End Function

        Private Shared Sub WriteTimelineView(sheet As WorksheetPart, name As String, caption As String, scrollPosition As DateTime)
            Dim part = sheet.TimeLineParts.SingleOrDefault()
            If part Is Nothing Then
                part = sheet.AddNewPart(Of TimeLinePart)()
                part.Timelines = New X15.Timelines()
                Dim extensions = sheet.Worksheet.GetFirstChild(Of WorksheetExtensionList)()
                If extensions Is Nothing Then
                    extensions = New WorksheetExtensionList()
                    sheet.Worksheet.AddChild(extensions)
                End If
                extensions.AppendChild(New WorksheetExtension(
                    New X15.TimelineReferences(New X15.TimelineReference With {.Id = sheet.GetIdOfPart(part)})) With {.Uri = TimelineWorksheetExtensionUri})
            End If
            Dim timeline As New X15.Timeline With {.Name = name, .Cache = name, .Caption = caption, .Level = 2UI,
                .SelectionLevel = 2UI, .ScrollPosition = scrollPosition}
            part.Timelines.AppendChild(timeline)
            part.Timelines.Save()
        End Sub

    End Class

End Namespace
