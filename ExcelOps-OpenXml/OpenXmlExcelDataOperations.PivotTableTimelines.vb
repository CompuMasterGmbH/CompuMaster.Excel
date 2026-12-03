Imports System.Globalization
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X15 = DocumentFormat.OpenXml.Office2013.Excel
Imports OfficeTimeline = DocumentFormat.OpenXml.Office2013.Drawing.TimeSlicer

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const TimelineWorkbookExtensionUri As String = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}"
        Private Const TimelineWorksheetExtensionUri As String = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}"
        Private Const TimelineDrawingNamespace As String = "http://schemas.microsoft.com/office/drawing/2012/timeslicer"

        ''' <summary>Creates a timeline for a date field of a local worksheet PivotTable.</summary>
        ''' <param name="reportSheetName">Worksheet containing the connected PivotTable.</param>
        ''' <param name="pivotTableName">Name of the connected PivotTable.</param>
        ''' <param name="sourceField">Ungrouped date field on a row or column axis.</param>
        ''' <param name="anchor">Rectangle on the worksheet that will contain the timeline.</param>
        ''' <param name="name">Unique workbook name of the timeline cache and view.</param>
        ''' <param name="caption">Visible caption, or null to display the source field name.</param>
        ''' <remarks>Starts with an unfiltered monthly view. A field that already has active filters needs to be cleared before adding the timeline.</remarks>
        Public Sub AddPivotTimeline(reportSheetName As String, pivotTableName As String, sourceField As String,
                                    anchor As ExcelRange, name As String, Optional caption As String = Nothing)
            ValidateDrawingRange(anchor)
            ValidateEditableDefinedName(name)
            If caption IsNot Nothing Then XmlConvert.VerifyXmlChars(caption)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(reportSheetName)
                Dim target = GetWorksheetPart(anchor.SheetName)
                If If(target.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Adding a timeline to a protected worksheet")
                If WorkbookPart.Workbook.DefinedNames?.Elements(Of DefinedName)().
                   Any(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase)) = True OrElse
                   ReadPivotControls().Any(Function(item) String.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase)) OrElse
                   WorkbookPart.WorksheetParts.SelectMany(Function(item) item.Parts).Where(Function(item) TypeOf item.OpenXmlPart Is TimeLinePart).
                   SelectMany(Function(item) DirectCast(item.OpenXmlPart, TimeLinePart).Timelines.Elements(Of X15.Timeline)()).
                   Any(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("The workbook already uses this timeline name.", NameOf(name))
                End If
                Dim pivot = RequireWorksheetPivot(worksheet, pivotTableName)
                Dim layout = ReadEditablePivotLayout(reportSheetName, pivot)
                Dim cache = pivot.PivotTableCacheDefinitionPart.PivotCacheDefinition
                Dim cacheFields = cache.CacheFields.Elements(Of CacheField)().ToArray()
                Dim fieldNames = cacheFields.Select(Function(field) DecodeText(field.Name.Value)).ToArray()
                Dim fieldIndex = PivotFieldIndex(fieldNames, sourceField)
                Dim fieldName = fieldNames(fieldIndex)
                If Not layout.RowFields.Concat(layout.ColumnFields).Contains(fieldName, StringComparer.OrdinalIgnoreCase) OrElse
                   cacheFields(fieldIndex).GetFirstChild(Of FieldGroup)() IsNot Nothing Then
                    Throw UnsupportedOperation("Adding a timeline without an ungrouped date field on a PivotTable axis")
                End If
                If layout.AxisFilters.Any(Function(filter) String.Equals(filter.Field, fieldName, StringComparison.OrdinalIgnoreCase)) OrElse
                   layout.DateFilters.Any(Function(filter) String.Equals(filter.Field, fieldName, StringComparison.OrdinalIgnoreCase)) Then
                    Throw UnsupportedOperation("Adding a timeline to a filtered date field")
                End If
                Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
                If cacheFields(fieldIndex).GetFirstChild(Of SharedItems)()?.ChildElements.Any(Function(item) item.LocalName = "n") = True Then
                    ValidatePivotTimelineSourceDates(cache, fieldIndex)
                End If
                Dim dates = ReadPivotTimelineDates(cacheFields(fieldIndex), date1904, rewriteItems:=False)
                Dim earliest = dates.First.Date
                Dim ending = TimelineEndDate(dates.Last)

                Dim reportId = WorkbookPart.GetIdOfPart(worksheet)
                Dim targetId = WorkbookPart.GetIdOfPart(target)
                Dim pivotId = worksheet.GetIdOfPart(pivot)
                Dim sheetId = WorkbookSheets().Single(Function(sheet) sheet.Id.Value = reportId).SheetId.Value
                Dim reportName = pivot.PivotTableDefinition.Name.Value
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim report = DirectCast(book.GetPartById(reportId), WorksheetPart)
                            Dim localCache = DirectCast(report.GetPartById(pivotId), PivotTablePart).PivotTableCacheDefinitionPart.PivotCacheDefinition
                            ReadPivotTimelineDates(localCache.CacheFields.Elements(Of CacheField)().ElementAt(fieldIndex), date1904, rewriteItems:=True)
                            Dim compatibilityId = EnsureSlicerPivotCacheId(book, localCache)
                            localCache.Save()
                            WritePivotTimelineCache(book, name, fieldName, sheetId, reportName, compatibilityId, earliest, ending)
                            Dim viewSheet = DirectCast(book.GetPartById(targetId), WorksheetPart)
                            WritePivotTimelineView(viewSheet, name, If(caption, fieldName), earliest)
                            AddPivotControlDrawing(viewSheet, anchor, name, New OfficeTimeline.TimeSlicer With {.Name = name},
                                                   "tsle", TimelineDrawingNamespace)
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

        Private Shared Sub WritePivotTimelineCache(book As WorkbookPart, name As String, fieldName As String, sheetId As UInteger,
                                                    reportName As String, compatibilityId As UInteger, earliest As DateTime, ending As DateTime)
            Dim ns = PivotTimelineNamespace
            Dim root As New XElement(ns + "timelineCacheDefinition", New XAttribute("name", name), New XAttribute("sourceName", fieldName),
                New XElement(ns + "pivotTables", New XElement(ns + "pivotTable", New XAttribute("tabId", sheetId), New XAttribute("name", reportName))),
                New XElement(ns + "state", New XAttribute("minimalRefreshVersion", 6), New XAttribute("lastRefreshVersion", 6),
                    New XAttribute("pivotCacheId", compatibilityId), New XAttribute("filterType", "unknown"),
                    New XElement(ns + "bounds", New XAttribute("startDate", FormatPivotTimelineDate(earliest)),
                                 New XAttribute("endDate", FormatPivotTimelineDate(ending)))))
            Dim part = book.AddNewPart(Of TimeLineCachePart)()
            part.TimelineCacheDefinition = New X15.TimelineCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
            part.TimelineCacheDefinition.Save()
            Dim workbook = book.Workbook
            Dim extensions = workbook.GetFirstChild(Of WorkbookExtensionList)()
            If extensions Is Nothing Then extensions = workbook.AppendChild(New WorkbookExtensionList())
            Dim extension = extensions.Elements(Of WorkbookExtension)().
                FirstOrDefault(Function(item) String.Equals(item.Uri?.Value, TimelineWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase))
            If extension Is Nothing Then extension = extensions.AppendChild(New WorkbookExtension With {.Uri = TimelineWorkbookExtensionUri})
            Dim references = extension.GetFirstChild(Of X15.TimelineCacheReferences)()
            If references Is Nothing Then references = extension.AppendChild(New X15.TimelineCacheReferences())
            references.AppendChild(New X15.TimelineCacheReference With {.Id = book.GetIdOfPart(part)})
            If workbook.DefinedNames Is Nothing Then workbook.AddChild(New DefinedNames())
            workbook.DefinedNames.AppendChild(New DefinedName("#N/A") With {.Name = name})
        End Sub

        Private Shared Sub WritePivotTimelineView(sheet As WorksheetPart, name As String, caption As String, earliest As DateTime)
            Dim part = sheet.Parts.Select(Function(item) TryCast(item.OpenXmlPart, TimeLinePart)).OfType(Of TimeLinePart)().SingleOrDefault()
            If part Is Nothing Then
                part = sheet.AddNewPart(Of TimeLinePart)()
                part.Timelines = New X15.Timelines()
                Dim extensions = sheet.Worksheet.GetFirstChild(Of WorksheetExtensionList)()
                If extensions Is Nothing Then extensions = sheet.Worksheet.AppendChild(New WorksheetExtensionList())
                extensions.AppendChild(New WorksheetExtension(
                    New X15.TimelineReferences(New X15.TimelineReference With {.Id = sheet.GetIdOfPart(part)})) With {.Uri = TimelineWorksheetExtensionUri})
            End If
            Dim timeline As New XElement(PivotTimelineNamespace + "timeline", New XAttribute("name", name),
                New XAttribute("cache", name), New XAttribute("caption", caption), New XAttribute("level", 2),
                New XAttribute("selectionLevel", 2), New XAttribute("scrollPosition", FormatPivotTimelineDate(earliest)))
            part.Timelines.AppendChild(New X15.Timeline(timeline.ToString(SaveOptions.DisableFormatting)))
            part.Timelines.Save()
        End Sub

        Private Shared Function TimelineEndDate(latest As DateTime) As DateTime
            Return If(latest.Year < 9999, New DateTime(latest.Year + 1, 1, 1), latest.Date)
        End Function

        Private Shared Function FormatPivotTimelineDate(value As DateTime) As String
            Return value.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)
        End Function

    End Class

End Namespace
