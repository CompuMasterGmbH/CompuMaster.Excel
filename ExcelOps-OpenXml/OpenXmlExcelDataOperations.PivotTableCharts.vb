Imports System.Globalization
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared Function PivotChartParts(book As WorkbookPart) As IEnumerable(Of ChartPart)
            Dim worksheets = book.WorksheetParts.Select(Function(part) part.DrawingsPart)
            Dim chartSheets = book.ChartsheetParts.Select(Function(part) part.DrawingsPart)
            Return worksheets.Concat(chartSheets).Where(Function(drawing) drawing IsNot Nothing).
                SelectMany(Function(drawing) drawing.ChartParts).Distinct()
        End Function

        Private Shared Function LocalPivotChartSource(part As ChartPart) As (Sheet As String, Name As String)
            Dim source = part.ChartSpace?.GetFirstChild(Of ChartXml.PivotSource)()
            Dim name = source?.ChildElements.FirstOrDefault(Function(item) item.LocalName = "name")?.InnerText
            If String.IsNullOrEmpty(name) Then Return (Nothing, Nothing)
            Dim separator = name.LastIndexOf("!"c)
            If separator < 0 OrElse separator = name.Length - 1 Then Return (Nothing, Nothing)
            Dim workbook = name.LastIndexOf("]"c, separator)
            Dim sheet = name.Substring(workbook + 1, separator - workbook - 1)
            Return (sheet.Trim("'"c).Replace("''", "'"), name.Substring(separator + 1).Trim("'"c))
        End Function

        Private Shared Function SamePivotChartSource(source As (Sheet As String, Name As String), sheetName As String, tableName As String) As Boolean
            Return String.Equals(source.Sheet, sheetName, StringComparison.OrdinalIgnoreCase) AndAlso
                String.Equals(source.Name, tableName, StringComparison.OrdinalIgnoreCase)
        End Function

        Private Sub RefreshPivotCharts(book As WorkbookPart, reports As PivotReport())
            If reports.Length = 0 Then Return
            Dim formats As New Dictionary(Of PivotReport, List(Of XElement))
            Dim chartIndexes As New Dictionary(Of PivotReport, Integer)
            For Each part In PivotChartParts(book)
                Dim source = LocalPivotChartSource(part)
                Dim report = reports.FirstOrDefault(Function(item) SamePivotChartSource(source, item.Target.SheetName, item.Name))
                If report Is Nothing Then Continue For
                Dim chart = OpenXmlChartModel.ChartNamespace
                Dim model = XElement.Parse(part.ChartSpace.OuterXml, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                Dim plot = model.Element(chart + "chart")?.Element(chart + "plotArea")
                Dim types = If(plot?.Elements().Where(Function(item) item.Elements(chart + "ser").Any()).ToArray(), Array.Empty(Of XElement)())
                If types.Length <> 1 OrElse Not {"barChart", "lineChart", "areaChart", "pieChart", "doughnutChart"}.Contains(types(0).Name.LocalName) Then
                    Throw UnsupportedOperation("Refreshing a PivotChart with this chart type or combination")
                End If
                Dim chartIndex As Integer
                chartIndexes.TryGetValue(report, chartIndex)
                Dim entries As List(Of XElement) = Nothing
                If Not formats.TryGetValue(report, entries) Then
                    entries = New List(Of XElement)
                    formats.Add(report, entries)
                End If
                RefreshPivotChartSeries(types(0), report, chartIndex, entries)
                chartIndexes(report) = chartIndex + 1
                part.ChartSpace = New ChartXml.ChartSpace(model.ToString(SaveOptions.DisableFormatting))
                part.ChartSpace.Save()
            Next
            For Each entry In formats
                Dim report = entry.Key
                Dim sheet = book.Workbook.Sheets.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Sheet)().
                    Single(Function(item) String.Equals(item.Name.Value, report.Target.SheetName, StringComparison.OrdinalIgnoreCase))
                Dim worksheet = DirectCast(book.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim part = RequireWorksheetPivot(worksheet, report.Name)
                Dim element = PivotElement("chartFormats", New XAttribute("count", entry.Value.Count), entry.Value)
                part.PivotTableDefinition.AddChild(New DocumentFormat.OpenXml.Spreadsheet.ChartFormats(element.ToString(SaveOptions.DisableFormatting)))
                part.PivotTableDefinition.Save()
            Next
        End Sub

        Private Sub RefreshPivotChartSeries(chartType As XElement, report As PivotReport, chartIndex As Integer, formats As List(Of XElement))
            Dim chart = OpenXmlChartModel.ChartNamespace
            Dim existing = chartType.Elements(chart + "ser").ToArray()
            Dim plotRows = report.RowBands.Where(Function(item) item.Path.Length = report.RowFields.Length).ToArray()
            Dim leafColumns = report.ColumnBands.Select(Function(band, index) (Band:=band, Index:=index)).
                Where(Function(item) item.Band.Path.Length = report.ColumnFields.Length).ToArray()
            Dim first = report.Target
            Dim last = report.Bounds.AddressEnd
            Dim legendNames = existing.ToDictionary(Function(item) item,
                Function(item) item.Element(chart + "tx")?.Descendants(chart + "v").FirstOrDefault()?.Value)
            Dim categories = PivotChartCategories(report, plotRows)
            Dim series As New List(Of XElement)
            Dim used As New HashSet(Of XElement)
            For Each group In leafColumns
                For measureIndex = 0 To report.Measures.Length - 1
                    Dim measure = report.Measures(measureIndex)
                    Dim labels = Enumerable.Range(0, group.Band.Path.Length).Select(Function(level) Convert.ToString(
                        PivotBandLabel(report, report.ColumnFields, group.Band, level), CultureInfo.InvariantCulture)).Append(measure.Caption)
                    Dim caption = String.Join(" - ", labels)
                    Dim previous = existing.FirstOrDefault(Function(item) String.Equals(legendNames(item), caption, StringComparison.Ordinal))
                    Dim ix = series.Count
                    Dim original = If(previous, existing.ElementAtOrDefault(ix))
                    If original IsNot Nothing AndAlso Not used.Add(original) Then original = Nothing
                    Dim nextSeries = If(original Is Nothing, New XElement(chart + "ser"), New XElement(original))
                    If original Is Nothing Then
                        nextSeries.Add(New XElement(chart + "idx", New XAttribute("val", ix)), New XElement(chart + "order", New XAttribute("val", ix)))
                    End If
                    nextSeries.Element(chart + "idx").SetAttributeValue("val", ix)
                    nextSeries.Element(chart + "order").SetAttributeValue("val", ix)
                    Dim column = first.ColumnIndex + report.FirstDataColumn + group.Index * report.Measures.Length + measureIndex
                    Dim titleRange = PivotChartRange(first.SheetName, first.RowIndex, first.RowIndex + report.FirstDataRow - 1, column)
                    Dim title = New XElement(chart + "tx", New XElement(chart + "strRef", New XElement(chart + "f", titleRange),
                        New XElement(chart + "strCache", New XElement(chart + "ptCount", New XAttribute("val", 1)),
                            PivotChartPoint(0, caption))))
                    Dim oldTitle = nextSeries.Element(chart + "tx")
                    If oldTitle Is Nothing Then
                        nextSeries.Element(chart + "order").AddAfterSelf(title)
                    Else
                        oldTitle.ReplaceWith(title)
                    End If
                    Dim dataRange = PivotChartRange(first.SheetName, first.RowIndex + report.FirstDataRow, last.RowIndex, column)
                    Dim format = If(IsPivotPercentage(measure.Display), "0.00%", "General")
                    Dim cache = New XElement(chart + "numCache", New XElement(chart + "formatCode", format),
                        New XElement(chart + "ptCount", New XAttribute("val", plotRows.Length)))
                    For index = 0 To plotRows.Length - 1
                        Dim aggregate As PivotAggregate = Nothing
                        If Not report.Results.TryGetValue((plotRows(index), group.Band, measureIndex), aggregate) AndAlso
                            measure.Display = ExcelPivotValueDisplay.Normal Then Continue For
                        Dim value = PivotDisplayedValue(report, plotRows(index), group.Band, measureIndex, aggregate)
                        If value IsNot Nothing AndAlso Not TypeOf value Is FormulaError Then
                            cache.Add(PivotChartPoint(index, Convert.ToString(value, CultureInfo.InvariantCulture)))
                        End If
                    Next
                    Dim values = New XElement(chart + "val", New XElement(chart + "numRef", New XElement(chart + "f", dataRange), cache))
                    nextSeries.Elements(chart + "cat").Remove()
                    nextSeries.Elements(chart + "val").Remove()
                    Dim extension = nextSeries.Element(chart + "extLst")
                    If extension Is Nothing Then
                        nextSeries.Add(New XElement(categories), values)
                    Else
                        extension.AddBeforeSelf(New XElement(categories), values)
                    End If
                    series.Add(nextSeries)
                    Dim references = PivotElement("references", New XAttribute("count", group.Band.Path.Length + If(report.Measures.Length > 1, 1, 0)))
                    If report.Measures.Length > 1 Then references.Add(PivotChartAreaReference(4294967294UI, measureIndex))
                    For level = 0 To group.Band.Path.Length - 1
                        references.Add(PivotChartAreaReference(CUInt(report.ColumnFields(level)), group.Band.Path(level)))
                    Next
                    formats.Add(PivotElement("chartFormat", New XAttribute("chart", chartIndex), New XAttribute("format", ix),
                        New XAttribute("series", 1), PivotElement("pivotArea", New XAttribute("type", "data"),
                            New XAttribute("outline", 0), New XAttribute("fieldPosition", 0), references)))
                    If chartType.Name.LocalName = "pieChart" OrElse chartType.Name.LocalName = "doughnutChart" Then Exit For
                Next
                If (chartType.Name.LocalName = "pieChart" OrElse chartType.Name.LocalName = "doughnutChart") AndAlso series.Count > 0 Then Exit For
            Next
            If series.Count = 0 Then Throw UnsupportedOperation("Refreshing a PivotChart with no visible plotted series")
            existing(0).AddBeforeSelf(series)
            For Each item In existing
                item.Remove()
            Next
        End Sub

        Private Shared Function PivotChartAreaReference(field As UInteger, item As Integer) As XElement
            Return PivotElement("reference", New XAttribute("field", field), New XAttribute("count", 1), New XAttribute("selected", 0),
                PivotElement("x", New XAttribute("v", item)))
        End Function

        Private Shared Function PivotChartCategories(report As PivotReport, rows As PivotBand()) As XElement
            Dim chart = OpenXmlChartModel.ChartNamespace
            Dim start = report.Target
            Dim source = PivotChartRange(start.SheetName, start.RowIndex + report.FirstDataRow,
                report.Bounds.AddressEnd.RowIndex, start.ColumnIndex)
            If report.RowFields.Length = 1 Then
                Return New XElement(chart + "cat", New XElement(chart + "strRef", New XElement(chart + "f", source),
                    New XElement(chart + "strCache", New XElement(chart + "ptCount", New XAttribute("val", rows.Length)),
                        rows.Select(Function(row, index) PivotChartPoint(index, Convert.ToString(PivotBandLabel(report, report.RowFields, row, 0), CultureInfo.InvariantCulture))))))
            End If
            Dim cache = New XElement(chart + "multiLvlStrCache", New XElement(chart + "ptCount", New XAttribute("val", rows.Length)))
            For level = report.RowFields.Length - 1 To 0 Step -1
                Dim member = level
                Dim labels = New XElement(chart + "lvl")
                For row = 0 To rows.Length - 1
                    If row > 0 AndAlso level < report.RowFields.Length - 1 AndAlso PivotSharedPrefix(rows(row - 1), rows(row)) > level Then Continue For
                    labels.Add(PivotChartPoint(row, Convert.ToString(PivotBandLabel(report, report.RowFields, rows(row), member), CultureInfo.InvariantCulture)))
                Next
                cache.Add(labels)
            Next
            Return New XElement(chart + "cat", New XElement(chart + "multiLvlStrRef", New XElement(chart + "f", source), cache))
        End Function

        Private Shared Function PivotChartPoint(index As Integer, text As String) As XElement
            Dim chart = OpenXmlChartModel.ChartNamespace
            Return New XElement(chart + "pt", New XAttribute("idx", index), New XElement(chart + "v", text))
        End Function

        Private Shared Function PivotChartRange(sheet As String, firstRow As Integer, lastRow As Integer, column As Integer) As String
            Return QualifiedRangeAddress(New ExcelRange(New ExcelCell(sheet, firstRow, column, ExcelCell.ValueTypes.All),
                New ExcelCell(sheet, lastRow, column, ExcelCell.ValueTypes.All)))
        End Function

    End Class

End Namespace