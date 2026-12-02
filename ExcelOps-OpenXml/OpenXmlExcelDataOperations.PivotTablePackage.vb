Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly PivotNamespace As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Private Shared ReadOnly PivotRelationshipNamespace As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        Private Sub ValidatePivotReportArea(worksheet As WorksheetPart, report As PivotReport, oldBounds As ExcelRange,
                                            Optional replacing As PivotTablePart = Nothing)
            Dim bounds = report.Bounds
            If String.Equals(report.Source.SheetName, bounds.SheetName, StringComparison.OrdinalIgnoreCase) AndAlso
                IntersectsRange(report.Source, bounds) Then
                Throw New ArgumentException("The PivotTable would overlap its source range.")
            End If
            If MergedCells(bounds.SheetName).Any(Function(item) IntersectsRange(item, bounds)) OrElse
                worksheet.TableDefinitionParts.Any(Function(part) IntersectsRange(New ExcelRange(bounds.SheetName, CurrentTable(part).Reference.Value), bounds)) Then
                Throw New ArgumentException("The PivotTable would overlap an Excel table or merged cells.")
            End If
            If GroupedFormulaRanges(worksheet, bounds.SheetName, includeShared:=True).Any(Function(item) IntersectsRange(item, bounds)) Then
                Throw New ArgumentException("The PivotTable would overlap a multi-cell formula.")
            End If
            For Each pivot In worksheet.PivotTableParts
                If pivot Is replacing Then Continue For
                Dim location = pivot.PivotTableDefinition.Location
                Dim current As New ExcelRange(bounds.SheetName, location.Reference.Value)
                If location.RowPageCount?.Value > 0UI Then
                    Dim first = current.AddressStart
                    Dim row = CInt(System.Math.Max(0, CLng(first.RowIndex) - location.RowPageCount.Value - 1))
                    Dim column = CInt(System.Math.Min(16383, System.Math.Max(current.AddressEnd.ColumnIndex,
                        CLng(first.ColumnIndex) + 2L * If(location.ColumnsPerPage?.Value, 1UI) - 1)))
                    current = New ExcelRange(New ExcelCell(bounds.SheetName, row, first.ColumnIndex, ExcelCell.ValueTypes.All),
                        New ExcelCell(bounds.SheetName, current.AddressEnd.RowIndex, column, ExcelCell.ValueTypes.All))
                End If
                If IntersectsRange(current, bounds) Then Throw New ArgumentException("The PivotTable would overlap an existing PivotTable.")
            Next
            For Each entry In EnumerateWorksheetCells(GetSheetData(worksheet))
                If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, bounds) OrElse
                    (oldBounds IsNot Nothing AndAlso CellIsInRange(entry.RowIndex, entry.ColumnIndex, oldBounds)) Then Continue For
                Dim cell = entry.Value
                If cell.CellValue IsNot Nothing OrElse cell.InlineString IsNot Nothing OrElse cell.CellFormula IsNot Nothing OrElse
                    cell.CellMetaIndex IsNot Nothing OrElse cell.ValueMetaIndex IsNot Nothing Then
                    Throw New ArgumentException("The PivotTable would overwrite existing worksheet data at " &
                        ExcelCell.LocalCellAddress(entry.RowIndex, entry.ColumnIndex) & ".")
                End If
            Next
        End Sub

        Private Sub ApplyPivotReport(worksheet As WorksheetPart, existing As PivotTablePart, oldBounds As ExcelRange, report As PivotReport)
            If If(worksheet.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then
                Throw UnsupportedOperation("Changing a PivotTable on a protected worksheet")
            End If
            Dim sheetId = WorkbookPart.GetIdOfPart(worksheet)
            Dim pivotId = If(existing Is Nothing, Nothing, worksheet.GetIdOfPart(existing))
            Using changes As New StagedWorkbookChanges()
                changes.Add(Me,
                    Sub(book)
                        Dim sheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                        Dim data = GetSheetData(sheet)
                        If pivotId IsNot Nothing Then
                            RemovePivotParts(book, sheet, DirectCast(sheet.GetPartById(pivotId), PivotTablePart))
                            For Each entry In EnumerateWorksheetCells(data)
                                If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, oldBounds) Then Continue For
                                Dim cell = entry.Value
                                cell.CellFormula = Nothing
                                cell.CellValue = Nothing
                                cell.InlineString = Nothing
                                cell.DataType = Nothing
                                cell.CellMetaIndex = Nothing
                                cell.ValueMetaIndex = Nothing
                            Next
                        End If
                        If report IsNot Nothing Then
                            WritePivotParts(book, sheet, report)
                            WritePivotDisplay(data, report)
                            UpdateDimension(sheet.Worksheet, report.Target.SheetName,
                                report.Bounds.AddressEnd.RowIndex, report.Bounds.AddressEnd.ColumnIndex)
                        End If
                        SaveWorksheet(sheet.Worksheet, sheet)
                    End Sub)
                changes.Apply()
            End Using
        End Sub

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

        Private Shared Sub WritePivotParts(book As WorkbookPart, sheet As WorksheetPart, report As PivotReport)
            Dim caches = book.Workbook.PivotCaches
            If caches Is Nothing Then
                caches = New PivotCaches()
                book.Workbook.AddChild(caches)
            End If
            Dim cacheId = caches.Elements(Of PivotCache)().Select(Function(item) If(item.CacheId?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
            Dim cache = book.AddNewPart(Of PivotTableCacheDefinitionPart)()
            Dim records = cache.AddNewPart(Of PivotTableCacheRecordsPart)()
            Dim root = PivotCacheXml(report, cache.GetIdOfPart(records))
            cache.PivotCacheDefinition = New PivotCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
            cache.PivotCacheDefinition.Save()
            WritePivotRecords(records, report)
            caches.AppendChild(New PivotCache With {.CacheId = cacheId, .Id = book.GetIdOfPart(cache)})
            Dim part = sheet.AddNewPart(Of PivotTablePart)()
            part.AddPart(cache)
            part.PivotTableDefinition = New PivotTableDefinition(PivotDefinitionXml(report, cacheId).ToString(SaveOptions.DisableFormatting))
            part.PivotTableDefinition.Save()
        End Sub

        Private Shared Function PivotCacheXml(report As PivotReport, recordsId As String) As XElement
            Dim source As XElement
            If report.SourceName Is Nothing Then
                source = PivotElement("worksheetSource", New XAttribute("sheet", report.Source.SheetName),
                    New XAttribute("ref", WorksheetRuleAddress(report.Source)))
            Else
                source = PivotElement("worksheetSource", New XAttribute("name", report.SourceName))
            End If
            Dim cache As XElement = PivotElement("pivotCacheDefinition",
                New XAttribute(XNamespace.Xmlns + "r", PivotRelationshipNamespace.NamespaceName),
                New XAttribute(PivotRelationshipNamespace + "id", recordsId),
                New XAttribute("recordCount", report.Values.GetUpperBound(0)),
                New XAttribute("createdVersion", 5), New XAttribute("refreshedVersion", 5), New XAttribute("minRefreshableVersion", 3),
                PivotElement("cacheSource", New XAttribute("type", "worksheet"), source))
            If report.RefreshOnOpen Then cache.Add(New XAttribute("refreshOnLoad", 1))
            Dim fields = PivotElement("cacheFields", New XAttribute("count", report.Fields.Length))
            For index = 0 To report.Fields.Length - 1
                Dim axis = If(index = report.RowField, report.RowAxis, If(index = report.ColumnField, report.ColumnAxis, Nothing))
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
                    items.Add(New XAttribute("count", axis.Items.Count), axis.Items.Select(AddressOf PivotValueXml))
                End If
                fields.Add(PivotElement("cacheField", New XAttribute("name", EncodeText(report.Fields(index))), New XAttribute("numFmtId", 0), items))
            Next
            cache.Add(fields)
            Return cache
        End Function

        Private Shared Sub WritePivotRecords(part As PivotTableCacheRecordsPart, report As PivotReport)
            Dim records = report.Values.GetUpperBound(0)
            Dim spreadsheet = PivotNamespace.NamespaceName
            Using stream = part.GetStream(FileMode.Create, FileAccess.Write),
                  writer = XmlWriter.Create(stream, New XmlWriterSettings With {.Encoding = New System.Text.UTF8Encoding(False)})
                writer.WriteStartElement("pivotCacheRecords", spreadsheet)
                writer.WriteAttributeString("count", XmlConvert.ToString(records))
                For row = 1 To records
                    writer.WriteStartElement("r", spreadsheet)
                    For index = 0 To report.Fields.Length - 1
                        Dim value = report.Values(row, index)
                        Dim axis = If(index = report.RowField, report.RowAxis, If(index = report.ColumnField, report.ColumnAxis, Nothing))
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
            Dim definition = PivotElement("pivotTableDefinition", New XAttribute("name", report.Name), New XAttribute("cacheId", cacheId),
                New XAttribute("dataCaption", "Values"), New XAttribute("rowHeaderCaption", EncodeText(layout.RowCaption)),
                New XAttribute("colHeaderCaption", EncodeText(layout.ColumnCaption)), New XAttribute("grandTotalCaption", EncodeText(layout.TotalCaption)),
                New XAttribute("createdVersion", 5), New XAttribute("updatedVersion", 5), New XAttribute("minRefreshableVersion", 3),
                New XAttribute("useAutoFormatting", 1), New XAttribute("applyWidthHeightFormats", 1), New XAttribute("indent", 0),
                PivotElement("location", New XAttribute("ref", WorksheetRuleAddress(report.Bounds)),
                    New XAttribute("firstHeaderRow", 1), New XAttribute("firstDataRow", report.FirstDataRow), New XAttribute("firstDataCol", 1)))
            Dim fields = PivotElement("pivotFields", New XAttribute("count", report.Fields.Length))
            For index = 0 To report.Fields.Length - 1
                Dim field = PivotElement("pivotField", New XAttribute("showAll", 0))
                If index = report.RowField OrElse index = report.ColumnField Then
                    Dim isRow = index = report.RowField
                    Dim axis = If(isRow, report.RowAxis, report.ColumnAxis)
                    field.Add(New XAttribute("axis", If(isRow, "axisRow", "axisCol")),
                        PivotElement("items", New XAttribute("count", axis.Order.Length + 1),
                                     axis.Order.Select(Function(item) PivotElement("item", New XAttribute("x", item))),
                                     PivotElement("item", New XAttribute("t", "default"))))
                End If
                If index = report.ValueField Then field.Add(New XAttribute("dataField", 1))
                fields.Add(field)
            Next
            definition.Add(fields, PivotElement("rowFields", New XAttribute("count", 1), PivotElement("field", New XAttribute("x", report.RowField))),
                PivotAxisItemsXml("rowItems", report.RowAxis))
            If report.ColumnAxis IsNot Nothing Then
                definition.Add(PivotElement("colFields", New XAttribute("count", 1), PivotElement("field", New XAttribute("x", report.ColumnField))),
                    PivotAxisItemsXml("colItems", report.ColumnAxis))
            Else
                definition.Add(PivotElement("colItems", New XAttribute("count", 1), PivotElement("i")))
            End If
            definition.Add(PivotElement("dataFields", New XAttribute("count", 1),
                PivotElement("dataField", New XAttribute("name", EncodeText(report.ValueCaption)), New XAttribute("fld", report.ValueField),
                             New XAttribute("subtotal", PivotAggregationToken(layout.Aggregation)), New XAttribute("baseField", 0), New XAttribute("baseItem", 0))))
            If layout.StyleName IsNot Nothing Then
                definition.Add(PivotElement("pivotTableStyleInfo", New XAttribute("name", EncodeText(layout.StyleName)),
                    New XAttribute("showRowHeaders", 1), New XAttribute("showColHeaders", 1),
                    New XAttribute("showRowStripes", 0), New XAttribute("showColStripes", 0), New XAttribute("showLastColumn", 1)))
            End If
            Return definition
        End Function

        Private Shared Function PivotAxisItemsXml(name As String, axis As PivotAxis) As XElement
            Return PivotElement(name, New XAttribute("count", axis.Order.Length + 1),
                Enumerable.Range(0, axis.Order.Length).Select(Function(index) PivotElement("i", PivotElement("x", New XAttribute("v", index)))),
                PivotElement("i", New XAttribute("t", "grand"), PivotElement("x")))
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

        Private Sub WritePivotDisplay(data As SheetData, report As PivotReport)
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
            Dim axis = report.ColumnAxis
            If axis Is Nothing Then
                WritePivotCell(rows(0), first.ColumnIndex, report.Layout.RowCaption)
                WritePivotCell(rows(0), first.ColumnIndex + 1, report.ValueCaption)
            Else
                WritePivotCell(rows(0), first.ColumnIndex, report.ValueCaption)
                WritePivotCell(rows(0), first.ColumnIndex + 1, report.Layout.ColumnCaption)
                WritePivotCell(rows(1), first.ColumnIndex, report.Layout.RowCaption)
                For index = 0 To axis.Order.Length - 1
                    WritePivotCell(rows(1), first.ColumnIndex + 1 + index, If(axis.Items(axis.Order(index)), "(blank)"))
                Next
                WritePivotCell(rows(1), last.ColumnIndex, report.Layout.TotalCaption)
            End If
            For index = 0 To report.RowAxis.Order.Length - 1
                WritePivotCell(rows(report.FirstDataRow + index), first.ColumnIndex, If(report.RowAxis.Items(report.RowAxis.Order(index)), "(blank)"))
            Next
            WritePivotCell(rows(rows.Length - 1), first.ColumnIndex, report.Layout.TotalCaption)
            For Each entry In report.Results
                Dim row = If(entry.Key.Row < 0, rows.Length - 1, report.FirstDataRow + report.RowAxis.DisplayIndexes(entry.Key.Row))
                Dim column = If(entry.Key.Column < 0, last.ColumnIndex, first.ColumnIndex + 1 + axis.DisplayIndexes(entry.Key.Column))
                WritePivotCell(rows(row), column, entry.Value.Value(report.Layout.Aggregation))
            Next
        End Sub

        Private Sub WritePivotCell(row As Row, columnIndex As Integer, value As Object)
            Dim rowIndex = CInt(row.RowIndex.Value) - 1
            Dim cell = FindCell(row, rowIndex, columnIndex, True)
            If TypeOf value Is FormulaError Then
                cell.DataType = CellValues.Error
                cell.CellValue = New CellValue(DirectCast(value, FormulaError).Code)
                Return
            End If
            Dim payload = CreateCellPayload(value)
            cell.DataType = payload.DataType
            cell.CellValue = DirectCast(payload.CellValue?.CloneNode(True), CellValue)
            cell.InlineString = DirectCast(payload.InlineString?.CloneNode(True), InlineString)
        End Sub

    End Class

End Namespace